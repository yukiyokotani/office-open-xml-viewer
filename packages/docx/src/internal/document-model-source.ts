import { recordResourceDiagnostics } from '../resource-diagnostics.js';
import { resolveBundledAssetUrl } from '@silurus/ooxml-core/internal/bundled-asset-url';
import { resolveRegionalFormat, resolveCjkFallback } from '@silurus/ooxml-core';
import {
  activeFontSet,
  probeFontFamilyPresence,
  releaseFontFaces,
  unregisterEmbeddedFonts,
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
import { loadEmbeddedFonts } from '../embedded-fonts';
import { prepareServedFaceLines } from '../served-face-lines.js';
import { documentFontFaceFamilies } from '../layout/production-services.js';
import { unchangedLeadingPageCount } from '../layout/unchanged-pages.js';
import {
  documentLayoutRuntimeOf,
} from '../layout/runtime-state.js';
import type { DeepReadonly, DocumentLayout } from '../layout/types.js';
import { errorPageLayoutReady } from '../layout/document-layout-variants.js';
import { retainRenderWorkerDocumentLayout } from '../render-worker-layout.js';
import { layoutDocumentInputAsync } from '../layout/document.js';
import { layoutDocumentProgressively } from '../layout/progressive.js';
import { PaginationAbortError } from '../layout/pagination-scheduler.js';
import { normalizeLayoutOptions, type LayoutOptions } from '../layout/options.js';
import { publishDocxLayout } from '../document-layout-events.js';


import { DocxDocument, type DocxViewerLoadControl, type LoadOptions } from '../document.js';
import { selectModelSource, beginModelSourceLoad, effectiveModelSources, modelSourceWorker } from '@silurus/ooxml-core/internal/model-source';
import { deferred } from '@silurus/ooxml-core/internal/deferred';
import { disposeOnAbort } from '@silurus/ooxml-core/internal/abort';
import { documentVertAliasOpener } from '../vert-feature-alias-load.js';
/** Parse-request fields for an application-selected model source. */
function modelSourceFields(
  load: AdmittedModelSourceLoad,
): { source: AdmittedModelSourceLoad['module']; sourceTransfer?: readonly Transferable[]; sourceOwnerUrl: string } {
  // The source owner is an opt-in ESM sidecar. An inline OOXML worker contains
  // only this URL and imports the sidecar after a source is selected.
  const sourceOwnerUrl = resolveBundledAssetUrl(new URL(
    import.meta.env.DEV ? './worker-document-source.ts' : './docx-source-worker.mjs',
    import.meta.url,
  ).href, import.meta.url);
  return load.transfer.length > 0
    ? { source: load.module, sourceTransfer: load.transfer, sourceOwnerUrl }
    : { source: load.module, sourceOwnerUrl };
}

type SourceDocxFriend = Pick<DocxDocument, keyof DocxDocument> & Record<
  '_metrics' | '_cjkFallback' | '_regionalFormat' | '_parse' | '_mode' | '_threeD' | '_regionMap' |
  '_chartEx' | '_tiff' | '_document' | '_embeddedFontFaces' | '_nativeRouteFaces' | '_vertFeatureAliases' | '_nativeRouteFacesReleased' |
  '_loadFontSources' | '_source' | '_layoutObservers' | '_layoutAbort' | '_layoutSuspension' |
  '_replaceMainLayoutPublication' | '_isLayoutViewActive' | '_layoutLifecycle' |
  '_layoutCompletion' | '_resourceUsage' | '_progressive' | '_allowFootnoteContinuation' |
  '_mainThreadFallbackReason' | '_servedFaceProbe' | '_nativeRouteFaces' | '_nativeRouteFacesReleased' |
  '_lifetimeSignal',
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
      if (opts.math && doc._mode === 'worker' && !rendererDescriptors?.math) {
        console.warn(
          "[ooxml] a custom math renderer cannot cross the worker boundary; equations will be skipped in mode: 'worker'. Use the math renderer from @silurus/ooxml/math.",
        );
      }
      if (opts.threeD && doc._mode === 'worker' && !rendererDescriptors?.threeD) {
        console.warn(
          "[ooxml] a custom 3-D chart renderer cannot cross the worker boundary; charts use their 2-D family fallback in mode: 'worker'. Use the renderer from @silurus/ooxml/three-d.",
        );
      }
      doc._threeD = doc._mode === 'worker' ? undefined : opts.threeD;
      if (opts.regionMap && doc._mode === 'worker' && !rendererDescriptors?.regionMap) {
        console.warn(
          "[ooxml] a custom Region Map renderer cannot cross the worker boundary; geospatial charts use the unsupported-chart placeholder in mode: 'worker'. Use the renderer from @silurus/ooxml/region-map.",
        );
      }
      doc._regionMap = doc._mode === 'worker' ? undefined : opts.regionMap;
      if (opts.chartEx && doc._mode === 'worker' && !rendererDescriptors?.chartEx) {
        console.warn(
          "[ooxml] a custom ChartEx renderer cannot cross the worker boundary; ChartEx charts use the unsupported-chart placeholder in mode: 'worker'. Use the renderer from @silurus/ooxml/chart-ex.",
        );
      }
      doc._chartEx = doc._mode === 'worker' ? undefined : opts.chartEx;
      if (opts.tiff && doc._mode === 'worker' && !rendererDescriptors?.tiff) {
        console.warn(
          "[ooxml] a custom TIFF codec cannot cross the worker boundary; recognized TIFF images will use an unavailable-image placeholder in mode: 'worker'. Use the codec from @silurus/ooxml/tiff to display them.",
        );
      }
      doc._tiff = doc._mode === 'worker' ? undefined : opts.tiff;
      // ECMA-376 §17.8.1 / §17.8.3 — register the document's embedded fonts (via
      // the worker's zip-entry extraction) before the lazy first pagination, so
      // text measures/draws with the authored typeface. Worker mode does this
      // inside the worker (before it paginates); here it runs on the main thread.
      let embeddedMetrics: Awaited<ReturnType<typeof loadEmbeddedFonts>>['metrics'] | undefined;
      let embeddedRoutes: Awaited<ReturnType<typeof loadEmbeddedFonts>>['routes'] | undefined;
      if (doc._mode === 'main' && doc._document?.embeddedFonts?.length) {
        const loadingDocument = doc;
        const openingSource = doc._source;
        // Captured now: destroy() clears the field while fonts are prepared.
        const loadingModel = doc._document;
        const loadedEmbedded = await loadEmbeddedFonts(
          loadingModel,
          (p) => loadingDocument.getFontBytes(p),
          resourceOptions.policy.internalLimitScale,
          // Opened inside this load, which also waits for its faces. The
          // document holds the session from then on, so destroy() releases
          // it while registration is still pending
          // (vert-feature-alias-load.ts).
          openingSource
            ? documentVertAliasOpener(openingSource, loadingModel, {
                cancelled: () => !!signal?.aborted || loadingDocument._nativeRouteFacesReleased,
                hold: (session) => { loadingDocument._vertFeatureAliases = session; },
              })
            : undefined,
          () => !!signal?.aborted || loadingDocument._nativeRouteFacesReleased,
        );
        // A canceled load may finish registering faces after destroy() has
        // already drained this document's earlier acquisitions.
        if (signal?.aborted || doc._nativeRouteFacesReleased) {
          doc._vertFeatureAliases?.release();
          doc._vertFeatureAliases = null;
          unregisterEmbeddedFonts(loadedEmbedded.faces);
          throw new PaginationAbortError();
        }
        recordResourceDiagnostics(doc, loadedEmbedded.diagnostics);
        doc._embeddedFontFaces = loadedEmbedded.faces;
        embeddedMetrics = loadedEmbedded.metrics;
        embeddedRoutes = loadedEmbedded.routes;
      }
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
        const layoutDocument = doc;
        const runtime = documentLayoutRuntimeOf(doc);
        const serviceOptions = {
          internalLimitScale: resourceOptions.policy.internalLimitScale,
          allowFootnoteContinuation: doc._allowFootnoteContinuation,
          fontMetrics: embeddedMetrics,
          fontSubstitutes: declaredFontSubstitutions(optionFontSources(opts.fonts)),
          cjkFallback,
          embeddedRoutes,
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
        const probe = new AbortController();
        const onLoadAbort = () => probe.abort();
        signal?.addEventListener('abort', onLoadAbort, { once: true });
        doc._servedFaceProbe = probe;
        let servedFaceLines: Awaited<ReturnType<typeof prepareServedFaceLines>>;
        try {
          servedFaceLines = await prepareServedFaceLines(
            sourceFonts?.loaded, activeFontSet(), documentFontFaceFamilies(doc._source), undefined, probe.signal,
          );
        } finally {
          signal?.removeEventListener('abort', onLoadAbort);
          if (doc._servedFaceProbe === probe) doc._servedFaceProbe = null;
        }
        if (signal?.aborted || doc._nativeRouteFacesReleased) {
          releaseFontFaces(servedFaceLines.faces);
          throw new PaginationAbortError();
        }
        doc._nativeRouteFaces.push(servedFaceLines.faces);
        runtime.services = createLayoutServices(doc._source, {
          ...serviceOptions,
          vertAliases: doc._vertFeatureAliases ?? undefined,
          servedFaceLines,
          nativeRouteMetrics: nativeRoutes.nativeRouteMetrics,
        });
        const services = runtime.services;
        // A fatally unparseable document loads its error page here (#2248).
        const errorPage = errorPageLayoutReady(doc._source, signal);
        if (errorPage) await errorPage;
        const retained = retainRenderWorkerDocumentLayout(
          doc._source,
          services,
          runtime.defaultCurrentDateMs,
        );
        // Worker mode must build this layout to return parsedMeta. Main mode does
        // the same work here so layout failures reject load() in both modes.
        //
        // Sliced by default in main mode: the same pagination generator, drained across
        // event-loop turns instead of in one blocking call, then deposited in
        // the variant store so every later synchronous render selects it
        // normally. The layout is identical either way.
        // A fatally-unparseable document is served a synthetic error page by the
        // variant store's builder rather than being paginated at all; neither
        // slicing nor previewing may route around that substitution.
        const deferrable = doc._source.fatalParse === null;
        // The variant the caller will actually render, recorded as the active
        // view above BEFORE any geometry read (the metrics snapshot below
        // reads `pageCount`), so that priming, the store lookup on first
        // render, and every geometry accessor all agree on one key.
        const layoutOptions = runtime.activeLayoutOptions;
        if (!layoutOptions) throw new Error('Active layout view was not recorded at load');
        // A caller-signal load (#2674) whose document was destroyed (its
        // abort, or destroy()) publishes and notifies nothing more. Other
        // loads keep the previous behaviour.
        const dropped = () => !!control?.cancellation && layoutDocument._lifetimeSignal().aborted;
        const scheduler = {
          suspension: layoutDocument._layoutSuspension,
          onProgress: opts.onLayoutProgress
            ? (committedPages: number) => {
              if (!dropped()) {
                layoutDocument._layoutObservers.notify(
                  'onLayoutProgress', opts.onLayoutProgress, { committedUnits: committedPages },
                );
              }
            }
            : undefined,
        };
        if (deferrable && opts.progressiveLayout) {
          const store = retained.layoutVariants;
          // Narrowed once: the closures below outlive this block's control flow.
          const progressiveDocument = doc;
          const abort = new AbortController();
          progressiveDocument._layoutAbort = abort;
          // The opening checkpoint is itself laid out in scheduler slices, so the
          // first publication arrives asynchronously — this deferred is what
          // load() resolves on, exactly as the worker path's firstPublication.
          const firstPublication = deferred<void>();
          let publishedLayout: DeepReadonly<DocumentLayout> | null = null;
          let ownsPublication = true;
          const full = layoutDocumentProgressively(
            doc._source.bodyLayoutInput,
            services,
            layoutOptions,
            {
              scheduler: { ...scheduler, signal: abort.signal },
              onPreview: (preview) => {
                if (!ownsPublication || dropped()) return;
                const first = publishedLayout === null;
                const unchangedPages = unchangedLeadingPageCount(publishedLayout?.pages, preview.layout.pages);
                // A prefix of a layout still being paginated: provisional.
                const retainedPreview = progressiveDocument._replaceMainLayoutPublication(
                  store,
                  layoutOptions,
                  publishedLayout,
                  preview.layout,
                  true,
                );
                if (retainedPreview === null) {
                  // A view change may evict this variant and a later geometry
                  // read may rebuild it authoritatively. The old drain has then
                  // lost its publication token and must never overwrite it.
                  ownsPublication = false;
                  return;
                }
                publishedLayout = retainedPreview;
                if (!first) {
                  // This background session still owns its store entry, but a
                  // runtime view switch may have selected a different entry.
                  // Never describe the inactive session as current document
                  // geometry; switching back reads its latest primed prefix.
                  if (!progressiveDocument._isLayoutViewActive(layoutOptions)) return;
                  // A later checkpoint: more pages are now available.
                  publishDocxLayout(progressiveDocument, {
                    pageCount: preview.layout.pages.length,
                    exact: preview.exact,
                    complete: false,
                    unchangedPages,
                  });
                  progressiveDocument._layoutObservers.notify('onLayoutPartial', opts.onLayoutPartial, {
                    availableUnits: preview.layout.pages.length,
                    exact: preview.exact,
                  });
                } else {
                  progressiveDocument._layoutLifecycle.begin();
                  publishDocxLayout(progressiveDocument, {
                    pageCount: preview.layout.pages.length,
                    exact: preview.exact,
                    complete: false,
                  });
                  firstPublication.resolve();
                }
              },
            },
          ).then((layout) => {
            // A load() still waiting on a dropped drain rejects; one already
            // resolved ignores this.
            if (dropped()) {
              progressiveDocument._layoutLifecycle.succeed();
              firstPublication.reject(new PaginationAbortError());
              return;
            }
            // Replace only the exact prefix this drain last published. A newer
            // synchronous rebuild of the same variant owns the key otherwise.
            let unchangedPages: number | undefined;
            if (ownsPublication) {
              unchangedPages = unchangedLeadingPageCount(publishedLayout?.pages, layout.pages);
              const authoritative = progressiveDocument._replaceMainLayoutPublication(
                store,
                layoutOptions,
                publishedLayout,
                layout,
                false,
              );
              if (authoritative === null) ownsPublication = false;
            }
            progressiveDocument._layoutLifecycle.succeed();
            publishDocxLayout(progressiveDocument, {
              // A runtime view switch can complete before this original
              // session. Publish the geometry the document actually exposes,
              // not the just-finished inactive session's page count.
              pageCount: progressiveDocument.pageCount,
              exact: true,
              complete: true,
              // Only this session's own publications were on screen.
              ...(ownsPublication && progressiveDocument._isLayoutViewActive(layoutOptions)
                && unchangedPages !== undefined ? { unchangedPages } : {}),
            });
            // The terminal success callback fires exactly once per load,
            // whether or not any partial was published — consumers must not
            // have to infer completion from document speed.
            progressiveDocument._layoutObservers.notifyTerminal(
              'onLayoutComplete', opts.onLayoutComplete,
            );
            // Nothing was published: there was nothing to show early, so
            // load() resolves here, on the layout that would have been built
            // anyway. Resolving an already-resolved deferred is a no-op.
            firstPublication.resolve();
          });
          // Never awaited raw: once a publication resolves load(), a later
          // failure can no longer reject it and must surface through
          // waitUntilLayoutComplete() instead of as an unhandled rejection.
          progressiveDocument._layoutCompletion = full.catch((error: unknown) => {
            if (publishedLayout === null) {
              // Nothing was shown early, so this is still load()'s own
              // rejection — including an abort, which for an un-resolved
              // load() means the caller's await must not hang forever.
              firstPublication.reject(error);
              return;
            }
            // An aborted drain means the document was destroyed or replaced,
            // not that layout failed. Settle quietly: there is nobody left to
            // tell, and `waitUntilLayoutComplete` must not reject for it.
            if (error instanceof PaginationAbortError) {
              progressiveDocument._layoutLifecycle.succeed();
              return;
            }
            const layoutError = progressiveDocument._layoutLifecycle.fail(error);
            publishDocxLayout(progressiveDocument, {
              pageCount: progressiveDocument.pageCount,
              exact: false,
              complete: false,
              error: layoutError,
            });
            progressiveDocument._layoutObservers.notifyTerminal(
              'onLayoutComplete', opts.onLayoutComplete, layoutError,
            );
          });
          await firstPublication.promise;
        } else if (deferrable && (opts.sliceLayout !== false || opts.onLayoutProgress)) {
          for (;;) {
            checkAbort();
            const requestedView = control?.requestedView();
            const currentOptions = requestedView === undefined
              ? layoutOptions
              : normalizeLayoutOptions(opts.currentDate, runtime.defaultCurrentDateMs, requestedView);
            runtime.activeLayoutOptions = currentOptions;
            const abort = new AbortController();
            let viewChanged = false;
            const unsubscribe = control?.subscribeViewChange(() => {
              // Re-sending the in-flight view during progress is not a layout
              // change. A distinct request still cancels this slice once.
              const requested = control.requestedView();
              if (viewChanged || requested === undefined
                || (requested === true) === (currentOptions.showTrackedChanges === true)) return;
              viewChanged = true;
              abort.abort();
            });
            doc._layoutAbort = abort;
            try {
              const layout = await layoutDocumentInputAsync(
                doc._source.bodyLayoutInput,
                services,
                currentOptions,
                { ...scheduler, signal: abort.signal },
              );
              checkAbort();
              if (viewChanged) continue;
              retained.layoutVariants.prime(currentOptions, layout);
              break;
            } catch (error) {
              if (error instanceof PaginationAbortError && viewChanged && !signal?.aborted) continue;
              throw error;
            } finally {
              unsubscribe?.();
              doc._layoutAbort = null;
            }
          }
        } else {
          // Build the variant that will be rendered, not the default one.
          retained.layoutVariants.layoutFor(layoutOptions);
        }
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
  const listeners = new Map<EventListenerOrEventListenerObject, EventListener>();
  return modelSourceWorker(worker, {
    discriminator: 'type',
    load,
    parseMessage: (wire) => ({ ...wire, ...modelSourceFields(load),
      ...(opts.showTrackedChanges === undefined ? {} : { showTrackedChanges: opts.showTrackedChanges }) }),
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
