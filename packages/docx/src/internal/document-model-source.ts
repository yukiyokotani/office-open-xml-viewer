import { resolveBundledAssetUrl } from '@silurus/ooxml-core/internal/bundled-asset-url';
import { resolveRegionalFormat, resolveCjkFallback } from '@silurus/ooxml-core';
import {
  probeFontFamilyPresence,
  releaseFontFaces,
  type AdmittedModelSourceLoad,
  workerRendererDescriptors,
} from '@silurus/ooxml-core';
import {
  disposeRejectedLoad,
  normalizeLoadResourceOptions,
  OOXML_RESOURCE_METRICS_PROBE_TIMEOUT_MS,
  OoxmlResourceMetricsSession,
} from '@silurus/ooxml-core/worker';
import { documentHasMath, prepareMathRuns } from '../renderer';
import { createLayoutServices, prepareMainThreadNativeRouteMetrics } from '../layout-runtime.js';
import { mainThreadFallbackWarning } from '../main-thread-fallback.js';
import { declaredFontSubstitutions, docxFontPresence, docxFontPresenceFamilies, type DocxFontPresence } from '../font-plan.js';
import { optionFontSources } from '@silurus/ooxml-core/internal/font-sources';
import {
  documentLayoutRuntimeOf,
} from '../layout/runtime-state.js';
import { errorPageLayoutReady } from '../layout/document-layout-variants.js';
import { PaginationAbortError } from '../layout/pagination-scheduler.js';
import { normalizeLayoutOptions, type LayoutOptions } from '../layout/options.js';
import { DocxDocument, type DocxViewerLoadControl, type LoadOptions } from '../document.js';
import { selectModelSource, beginModelSourceLoad, effectiveModelSources, modelSourceWorker } from '@silurus/ooxml-core/internal/model-source';
import { deferred } from '@silurus/ooxml-core/internal/deferred';
import { warnCustomWorkerRenderers } from '@silurus/ooxml-core/internal/custom-renderer-warning';
import { disposeOnAbort } from '@silurus/ooxml-core/internal/abort';

type SourceDocxFriend = Pick<DocxDocument, keyof DocxDocument> & Record<
  '_allowFootnoteContinuation' | '_chartEx' | '_cjkFallback' | '_document' | '_layoutLoaded' |
  '_layoutObservers' | '_loadFontSources' | '_mainThreadFallbackReason' | '_measureServedFaces' |
  '_metrics' | '_mode' | '_nativeRouteFaces' | '_nativeRouteFacesReleased' | '_parse' |
  '_progressive' | '_regionMap' | '_regionalFormat' | '_registerEmbeddedFonts' |
  '_resourceUsage' | '_source' | '_threeD' | '_tiff' | '_vertFeatureAliases',
  any
>;

function adoptSourceView(doc: SourceDocxFriend, showTrackedChanges: boolean | undefined): void {
    if (showTrackedChanges === undefined) return;
    const runtime = documentLayoutRuntimeOf(doc);
    const active = runtime.activeLayoutOptions;
    if (!active || (active.showTrackedChanges === true) === showTrackedChanges) return;
    const next = normalizeLayoutOptions(active.currentDateMs, runtime.defaultCurrentDateMs, showTrackedChanges);
    runtime.activeLayoutOptions = next;
    if (doc._progressive) {
      (doc._progressive as { layoutOptions: LayoutOptions }).layoutOptions = next;
    }
}

export async function loadDocxModelSource(
  source: string | ArrayBuffer,
  opts: LoadOptions = {},
  control?: DocxViewerLoadControl,
): Promise<DocxDocument> {
    const signal = control?.signal;
    const checkAbort = () => { if (signal?.aborted) throw new PaginationAbortError(); };
    checkAbort();
    const cjkFallback = resolveCjkFallback(opts.cjkFallback);
    const resourceOptions = normalizeLoadResourceOptions(opts);
    const defaultCurrentDateMs = Date.now();
    const mode = opts.mode ?? 'main';
    // As DocxDocument.load: the font-source module loads while the source parses.
    if (mode === 'main' && opts.fonts) void import('../font-source-load.js').catch(() => undefined);
    const metrics = new OoxmlResourceMetricsSession({
      enabled: true,
      format: 'docx',
      mode,
      policy: resourceOptions.policy,
      onMetrics: resourceOptions.onResourceMetrics,
      emitToConsole: resourceOptions.debug,
    });
    control?.cancellation?.bind(metrics);
    try {
    if (mode === 'worker' && (typeof Worker === 'undefined' || typeof OffscreenCanvas === 'undefined')) {
      throw new Error("mode: 'worker' requires Worker and OffscreenCanvas support");
    }
    let buffer: ArrayBuffer;
    if (typeof source === 'string') {
      const res = await fetch(source, { signal });
      if (!res.ok) throw new Error(`Failed to fetch: ${res.status} ${res.statusText}`);
      buffer = await res.arrayBuffer();
    } else {
      buffer = source;
    }
    checkAbort();
    // An application-supplied model source claims its input from the raw bytes
    // before OOXML container resolution. Selection happens once: an
    // unclaimed input continues on the OOXML path with every source option
    // cleared, so it is never offered to the sources again.
    const selected = selectModelSource(
      effectiveModelSources(opts.legacyDoc, opts.odt), 'docx', new Uint8Array(buffer), control?.cancellation && signal,
    );
    if (!selected) return DocxDocument.load(buffer, { ...opts, legacyDoc: undefined, odt: undefined });
    const sourceLoad = beginModelSourceLoad(selected, 'docx', control?.cancellation);
    try {
    // Resolve the container on the main thread before spinning up the worker.
    // Container errors remain typed OoxmlError instances here; `instanceof`
    // would not survive the worker boundary.
    metrics.setSourceBytes(buffer.byteLength);
    metrics.checkpoint('container ready');
    // The render worker is reachable only through this dynamic import, so
    // main-mode bundles never pull in its (renderer-bearing) chunk.
    const createWorker: () => Worker = mode === 'worker'
      ? (await import('../render-worker-host')).createRenderWorker
      : ((Inline) => () => new Inline())((await import('../worker-source.ts?worker&inline')).default);
    // An abort while the worker factory loaded (#2674) starts no worker.
    if (control?.cancellation) checkAbort();
    const worker = createWorker();
    let doc: SourceDocxFriend | undefined;
    let publicDoc: DocxDocument | undefined;
    let disposed = false;
    const abortDocument = () => {
      if (disposed || !doc) return;
      disposed = true;
      doc.destroy();
    };
    const wiredWorker = sourceWorker(worker, sourceLoad, opts, (view) => { if (doc) adoptSourceView(doc, view); });
    const rendererDescriptors = mode === 'worker' ? workerRendererDescriptors(opts) : undefined;
    const workerProgressive = mode === 'worker' && !!opts.progressiveLayout;
    const releaseAbort = disposeOnAbort(signal, abortDocument);
    try {
      publicDoc = Reflect.construct(DocxDocument, [wiredWorker, mode, defaultCurrentDateMs, opts.wasmUrl, resourceOptions.policy.internalLimitScale]) as DocxDocument;
      // TypeScript's private members have no cross-module friend access;
      // the constructor above creates the real public class instance.
      doc = publicDoc as unknown as SourceDocxFriend;
      if (control?.cancellation) doc._layoutObservers.holdTerminal();
      checkAbort();
      doc._metrics = metrics;
      doc._cjkFallback = cjkFallback;
      doc._regionalFormat = resolveRegionalFormat(opts.regionalFormat);
      // Same library default as DocxDocument.load: continuation unless the
      // caller passes exactly false.
      doc._allowFootnoteContinuation = opts.allowFootnoteContinuation !== false;
      // The variant the caller will actually render, recorded for BOTH render
      // modes and recorded BEFORE the parse: geometry accessors and the
      // per-call option fill-in (`_withActiveView`) read it, the wire options
      // for every render/collect/hit-test request are filled from it, and in
      // worker mode the parse itself now carries it so the worker paginates
      // — and reports metadata for — this same variant rather than the
      // default one.
      const loadRuntime = documentLayoutRuntimeOf(doc);
      const initialLayoutOptions = normalizeLayoutOptions(
        opts.currentDate,
        loadRuntime.defaultCurrentDateMs,
        opts.showTrackedChanges === true,
      );
      loadRuntime.activeLayoutOptions = initialLayoutOptions;
      // In worker mode the worker preloads fonts before paginating (pagination
      // measures text), so the flag is forwarded; in main mode fonts are loaded
      // here after parse, before the lazy first pagination.
      await doc._parse(
        buffer,
        resourceOptions.policy,
        mode === 'worker' ? opts.fonts : undefined,
        opts.workerTimeoutMs,
        (usage: import('@silurus/ooxml-core').OoxmlResourceUsageSnapshot) => metrics.observeUsage(usage),
        rendererDescriptors,
        workerProgressive
          ? {
              onPartial: opts.onLayoutPartial,
              onComplete: opts.onLayoutComplete,
              onProgress: opts.onLayoutProgress,
              layoutOptions: initialLayoutOptions,
              abort: new AbortController(),
              firstPublication: deferred<void>(),
              published: false,
              settled: false,
            }
          : undefined,
      );
      if (mode === 'worker' && doc._mode === 'main') {
        metrics.setMode('main');
        console.warn(mainThreadFallbackWarning(doc._mainThreadFallbackReason));
      }
      if (doc._mode === 'worker') warnCustomWorkerRenderers(opts, rendererDescriptors);
      doc._threeD = doc._mode === 'worker' ? undefined : opts.threeD;
      doc._regionMap = doc._mode === 'worker' ? undefined : opts.regionMap;
      doc._chartEx = doc._mode === 'worker' ? undefined : opts.chartEx;
      doc._tiff = doc._mode === 'worker' ? undefined : opts.tiff;
      // ECMA-376 §17.8.1 / §17.8.3 — register the document's embedded fonts (via
      // the worker's zip-entry extraction) before the lazy first pagination, so
      // text measures/draws with the authored typeface. Worker mode does this
      // inside the worker (before it paginates); here it runs on the main thread.
      const embedded = doc._mode === 'main' && doc._document?.embeddedFonts?.length
        ? await doc._registerEmbeddedFonts(doc._document, resourceOptions.policy.internalLimitScale, signal)
        : undefined;
      // Which authored families the host has installed (they paint as
      // themselves and are never demanded from a font source).
      const presence: DocxFontPresence = doc._mode === 'main' && doc._document
        ? docxFontPresence(await probeFontFamilyPresence(docxFontPresenceFamilies(doc._document, { fontDemand: !!opts.fonts })))
        : {};
      if (signal?.aborted) throw new PaginationAbortError();
      const { installedSubstituteFamilies, sourceFonts } = await doc._loadFontSources(opts.fonts, cjkFallback, presence, signal);
      // Equations are converted + rasterized before pagination (which reads their
      // extents synchronously). Requires the opt-in `math` engine; without it,
      // equations are skipped (and the engine asset is never bundled). Worker
      // mode performs the same preparation with the renderer's imported engine.
      let preparedMath;
      if (doc._mode === 'main' && opts.math && doc._document && documentHasMath(doc._document)) {
        preparedMath = await prepareMathRuns(doc._document, opts.math, control?.cancellation && signal);
      }
      checkAbort();
      if (doc._mode === 'main' && doc._document && doc._source) {
        const runtime = documentLayoutRuntimeOf(doc);
        const serviceOptions = {
          internalLimitScale: resourceOptions.policy.internalLimitScale,
          allowFootnoteContinuation: doc._allowFootnoteContinuation,
          fontMetrics: embedded?.metrics,
          fontSubstitutes: declaredFontSubstitutions(optionFontSources(opts.fonts)),
          cjkFallback,
          embeddedRoutes: embedded?.routes,
          sourceFonts,
          installedSubstituteFamilies,
          installedFamilies: presence.installed,
          mathResources: preparedMath?.records,
          mathDrawables: preparedMath?.drawables,
        };
        // Absent authored faces: see native-route-line-metrics.ts.
        const nativeRoutes = await prepareMainThreadNativeRouteMetrics(
          doc._source, doc._document, { fontSubstitutes: declaredFontSubstitutions(optionFontSources(opts.fonts)), cjkFallback },
        );
        // destroy() may have drained this document's faces while the
        // sentinels loaded: release a late acquisition before aborting.
        if (signal?.aborted || doc._nativeRouteFacesReleased) {
          releaseFontFaces(nativeRoutes.faces);
          throw new PaginationAbortError();
        }
        doc._nativeRouteFaces.push(nativeRoutes.faces);
        // As DocxDocument.load: served faces without readable tables, and
        // application FontFaces of authored families, are measured here
        // (served-face-lines.ts). destroy() or the load's signal ends the wait.
        const servedFaceLines = await doc._measureServedFaces(doc._source, sourceFonts?.loaded, signal);
        // An abort may land between that method's own check and its return.
        checkAbort();
        runtime.services = createLayoutServices(doc._source, {
          ...serviceOptions,
          vertAliases: doc._vertFeatureAliases ?? undefined,
          servedFaceLines,
          nativeRouteMetrics: nativeRoutes.nativeRouteMetrics,
        });
        // A fatally unparseable document loads its error page here (#2248).
        const errorPage = errorPageLayoutReady(doc._source, signal);
        if (errorPage) await errorPage;
        await doc._layoutLoaded(doc._source, runtime.services, opts, control);
      }
      // This final snapshot includes eager embedded-font extraction performed
      // after the parse response. Telemetry is strictly best-effort: a worker
      // failure or a silent worker may omit the newest counters, but must not
      // turn an otherwise successful load into a rejection or an endless wait.
      checkAbort();
      await doc._resourceUsage(
        opts.workerTimeoutMs ?? OOXML_RESOURCE_METRICS_PROBE_TIMEOUT_MS,
      ).then(
        (usage: import('@silurus/ooxml-core').OoxmlResourceUsageSnapshot | undefined) => metrics.observeUsage(usage),
        () => undefined,
      );
      metrics.checkpoint('model and layout ready');
      checkAbort();
      metrics.succeed({ pages: doc.pageCount });
      sourceLoad.release();
      return publicDoc;
    } catch (error) {
      disposeRejectedLoad(worker, doc ? abortDocument : undefined);
      throw error;
    } finally {
      releaseAbort();
    }
    } finally {
      sourceLoad.release();
    }
    } catch (error) {
      metrics.fail(error);
      throw error;
    }
  }

/** Decorate only the selected-source worker; the ordinary bridge stays unchanged. */
function sourceWorker(
  worker: Worker,
  load: AdmittedModelSourceLoad,
  opts: LoadOptions,
  adoptView: (value: boolean | undefined) => void,
): Worker {
  const sourceOwnerUrl = resolveBundledAssetUrl(new URL(
    import.meta.env.DEV ? './worker-document-source.ts' : './docx-source-worker.mjs',
    import.meta.url,
  ).href, import.meta.url);
  const listeners = new Map<EventListenerOrEventListenerObject, EventListener>();
  return modelSourceWorker(worker, {
    discriminator: 'type',
    load,
    sourceOwnerUrl,
    parseFields: opts.showTrackedChanges === undefined ? {} : { showTrackedChanges: opts.showTrackedChanges },
    member: (target, key) => {
      if (key === 'addEventListener') return (
        type: string, listener: EventListenerOrEventListenerObject, options?: AddEventListenerOptions,
      ) => {
        if (type !== 'message') return target.addEventListener(type, listener, options);
        const wrapped: EventListener = (event) => {
          const wire = (event as MessageEvent).data as {
            type?: string;
            viewDefaults?: { showTrackedChanges?: boolean };
            showTrackedChanges?: boolean;
          };
          if (opts.showTrackedChanges === undefined
            && (wire.type === 'documentSessionOpened' || wire.type === 'mainThreadVerticalFallback')) {
            adoptView(wire.viewDefaults?.showTrackedChanges);
          }
          if (wire.type === 'parsedMeta' || wire.type === 'layoutPartial') {
            adoptView(wire.showTrackedChanges);
          }
          if (typeof listener === 'function') listener(event);
          else listener.handleEvent(event);
        };
        listeners.set(listener, wrapped);
        target.addEventListener('message', wrapped, options);
      };
      if (key === 'removeEventListener') return (
        type: string, listener: EventListenerOrEventListenerObject, options?: EventListenerOptions,
      ) => target.removeEventListener(type, type === 'message' ? (listeners.get(listener) ?? listener) : listener, options);
      return undefined;
    },
  });
}
