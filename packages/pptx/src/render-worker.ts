import {
  answerWorkerRecycle,
  isWorkerRecycleRequest,
  WorkerActivity, markRealmNotRecyclable } from '@silurus/ooxml-core/internal/worker-recycling';
import { loadFontDemandCollector } from './font-demand-collector.js';
import { type CjkLang } from '@silurus/ooxml-core';
import init, { PptxArchive, reinit } from './wasm/pptx_parser.js';
import type { PptxTextRunInfo, TablePaintedExtent } from './renderer';
import type { TableRowHeightRule } from './types';
import { pptxSlideFaceFamilies } from './font-requests';
import { FontSourceSession, PptxInstalledFamilies, metafileFontDemand, pptxFontDemand } from './font-source-load.js';
import { assertFontSourceDescriptors, WorkerFontResolverClient, type FontSourceDescriptor } from '@silurus/ooxml-core/internal/font-sources';
import { installedOfficeFamilies, type FamilyPresenceCache } from './office-family-presence.js';
import {
  findPreflightMimeType,
  PresentationPreflightBuilder,
  type PresentationPreflight,
} from './presentation-preflight';
import { PptxSlideRepository } from './slide-repository';
import { loadPptxSlideFromCursor } from './slide-cursor-operation';
import { SlidePullWorker } from './slide-pull-worker';
import {
  bindMetafileFontDemand,
  bindMetafileFontFamilies,
  activeFontSet,
  createSymbolFaceOracleCache,
  loadNativeRouteSentinels,
  probeFontFamilyPresence,
  releaseFontFaces,
  unregisterEmbeddedFonts,
  decodeDataUrl,
  WasmParserHost,
  dropDecodedBitmapCache,
  dropSvgImageCache,
} from '@silurus/ooxml-core';
import type { OoxmlResourceUsageSnapshot } from '@silurus/ooxml-core';
import {
  archiveUnavailableError,
  decodeOoxmlResourceUsage,
  HARD_MAX_PPTX_CACHED_SLIDES,
  HARD_MAX_PPTX_CACHED_SLIDE_PROJECTION_BYTES,
  resourcePolicyForWasm,
  scaleInternalLimit,
  serializeWorkerError,
  loadWorkerRenderers,
  isWorkerSvgDecodeResponse,
  postOwnedImageBitmap,
  WorkerSvgDecodeClient,
  type LoadedWorkerRenderers,
  type WorkerSvgDecodeResponse,
} from '@silurus/ooxml-core/worker';
import { BoundedRawPartCache } from '@silurus/ooxml-core/internal/bounded-raw-part-cache';
import type {
  PresentationBootstrap,
  RenderWorkerRequest,
  RenderWorkerResponse,
} from './worker-protocol';
import {
  collectPptxSlideElementContexts,
  findPptxElementBoundsByIds,
  hitTestPptxSlideContext,
} from './element-selection';
import { findPptxPlacedElements } from './place-lookup';
import { loadEmbeddedFonts } from './embedded-fonts';
import { ProgressivePreflightGate } from './progressive-preflight-gate';
import type { WorkerPresentationSourceOwner, WorkerCursorArchive } from './internal/worker-presentation-source';

const host = new WasmParserHost<PptxArchive>(init, {
  freeArchive: (archive) => archive.free(),
  reinit,
});
let source: WorkerPresentationSourceOwner<PptxArchive> | undefined;
/** Row sizing for every table of the open source (RenderContext.tableRowHeightRule). */
let sourceTableRowHeightRule: TableRowHeightRule | undefined;


function executeArchive<T>(operation: (archive: WorkerCursorArchive) => T): T {
  if (source) return source.execute(operation);
  const archive = host.archive;
  if (!archive) throw archiveUnavailableError('Presentation not loaded');
  return host.run(() => operation(archive));
}

const slidePull = new SlidePullWorker(
  () => source?.cursor() ?? host.archive,
  undefined,
  (operation) => executeArchive(operation),
);

let preflight: PresentationPreflight | null = null;
// The worker owns one presentation and reserves its parse before replacing it.
let regionalFormat = 'en-US';
let cjkFallback: CjkLang | undefined;
let preflightBuilder: PresentationPreflightBuilder | null = null;
/** #1974 — failed slides of the loaded presentation (bounded). */
let presentationPartFailures: readonly import('./part-failures').PptxPartFailure[] = [];
/** This presentation's font-source session (LoadOptions.fonts) in self.fonts;
 * reset with every parse and on a failed parse, and gone with the worker. */
let fontSources: FontSourceSession | null = null;
let slides: PptxSlideRepository | null = null;
let availableSlideCount = 0;
const slideAvailabilityWaiters = new Set<() => void>();
const progressivePreflightGate = new ProgressivePreflightGate();
let generation = 0;
let nextOperationId = 1;
type PresentationLifecycleState = 'empty' | 'opening' | 'ready' | 'failed';
let presentationState: PresentationLifecycleState = 'empty';
let fontsLoaded: Promise<unknown> = Promise.resolve();
/** Authored-family presence in this worker realm (office-family-presence.ts). */
let familyPresence: FamilyPresenceCache = new Map();

async function installedFamiliesFor(families: readonly string[]): Promise<string[]> {
  const fontSet = activeFontSet();
  // The symbol-font oracle of each render asks its painting context through
  // the route sentinels (core symbol-face.ts).
  if (fontSet) await (symbolSentinels ??= loadNativeRouteSentinels(fontSet).catch(() => null));
  return installedOfficeFamilies(familyPresence, families, (fresh) => probeFontFamilyPresence(fresh, fontSet), fontSet);
}

let symbolSentinels: Promise<FontFace[] | null> | null = null;
/** Symbol-code verdicts across this document's renders, kept while the
 * worker realm's faces are unchanged (core createSymbolFaceOracleCache). */
let symbolFaces = createSymbolFaceOracleCache();

function releaseOfficeFonts(): void {
  // The released faces must not stay reachable through an oracle kept for a
  // render context (core symbol-face-cache.ts).
  symbolFaces.dispose();
  symbolFaces = createSymbolFaceOracleCache();
  void symbolSentinels?.then((faces) => { if (faces) releaseFontFaces(faces); });
  symbolSentinels = null;
  familyPresence = new Map();
}
let embeddedFontFaces: FontFace[] = [];
let embeddedFontAliases: ReadonlyMap<string, string> = new Map();
let embeddedFontAuthoredFamilies: ReadonlyMap<string, string> = new Map();
let resourceUsage: OoxmlResourceUsageSnapshot | undefined;
let renderers: LoadedWorkerRenderers = {};
let rawParts = BoundedRawPartCache.forPackage();
// Keep the renderer behind an explicit module boundary. The production worker
// is flattened into one self-contained asset, and a static function import can
// otherwise be hoisted past the initializers of shared DrawingML dependencies
// that are also reached by optional renderers. Awaiting the module preserves ESM
// initialization order before any text metrics use those shared unit constants.
const rendererModule = import('./renderer');
// These imports start once per worker realm and their settled promises are
// reused by every later document, so a failed import would outlive its
// document in a recycled worker: such a realm is not reused.
for (const pending of [rendererModule]) pending.catch(() => markRealmNotRecyclable());

function reservePresentationParse(): void {
  if (presentationState !== 'empty') {
    const error = new Error('this PPTX render worker already owns a presentation parse');
    error.name = 'PptxWorkerStateError';
    throw Object.assign(error, { code: 'ooxml-pptx-parse-already-started' });
  }
  presentationState = 'opening';
}

const rawPost = (message: unknown, transfer?: Transferable[]) =>
  (self.postMessage as (value: unknown, transfer?: Transferable[]) => void)(message, transfer);
const post = (message: RenderWorkerResponse, transfer?: Transferable[]) => rawPost(message, transfer);
const svgDecodeClient = new WorkerSvgDecodeClient(rawPost);
/** Runs `fontResolver` sources on main (core `resolver-bridge.ts`); reset
 * whenever the presentation's session is reset, so a reply for a released
 * session is dropped. */
const fontResolverClient = new WorkerFontResolverClient(rawPost);

function requirePreflight(): PresentationPreflight {
  if (preflight) return preflight;
  if (preflightBuilder?.acceptedSlideCount) return preflightBuilder.snapshot();
  throw new Error('No pptx loaded');
}

function requireSlides(): PptxSlideRepository {
  if (!slides) throw new Error('No pptx loaded');
  return slides;
}

let slideLimitScale = 1;

function loadSlide(slideIndex: number) {
  const operationId = nextOperationId++;
  const currentGeneration = generation;
  return slidePull.run(() => loadPptxSlideFromCursor(
    (operation) => executeArchive(operation),
    slideIndex,
    { operationId, generation: currentGeneration },
    preflightBuilder
      ? (index, slide, usage) => {
        resourceUsage = usage;
        return preflightBuilder?.prepareSlide(slide, usage);
      }
      : undefined,
    slideLimitScale,
  ));
}

function getMedia(path: string): Promise<Blob> {
  const mimeType = findPreflightMimeType(requirePreflight(), path);
  return rawParts.get(path, mimeType, () => slidePull.run(() => {
    const bytes = source ? source.extractMedia(path) : executeArchive((archive) => (archive as PptxArchive).extract_media(path));
    return new Blob([bytes as BlobPart], { type: mimeType });
  }));
}

function getImage(path: string, mimeType: string): Promise<Blob> {
  return rawParts.get(path, mimeType, () => slidePull.run(() => {
    const bytes = executeArchive((archive) => archive.extract_image(path));
    return new Blob([bytes as BlobPart], { type: mimeType });
  }));
}

function getFontBytes(path: string): Promise<Uint8Array> {
  return slidePull.run(() => {
    const bytes = source ? source.extractFont(path) : host.run(() => host.archive!.extract_font(path));
    return new Uint8Array(bytes as Uint8Array);
  });
}

/**
 * Drop the current presentation: what a parse does before it opens its file,
 * and what a recycle does (core recycling-pool.ts) before the worker waits
 * for its next owner. It leaves the archive to the next open, and the
 * lifecycle state to its caller.
 */
async function dropPresentation(): Promise<void> {
  // Invalidate suspended preflight before teardown itself can yield.
  generation += 1;
  releaseOfficeFonts();
  unregisterEmbeddedFonts(embeddedFontFaces);
  embeddedFontFaces = [];
  fontSources?.release();
  fontSources = null;
  fontResolverClient.reset();
  progressivePreflightGate.reset();
  await slidePull.reset();
  progressivePreflightGate.reset();
  slides?.clear();
  slides = null;
  preflight = null;
  preflightBuilder = null;
  presentationPartFailures = [];
  availableSlideCount = 0;
  wakeSlideAvailabilityWaiters();
  nextOperationId = 1;
  rawParts.clear();
  dropDecodedBitmapCache(getImage);
  dropSvgImageCache(getImage);
  fontsLoaded = Promise.resolve();
  embeddedFontAliases = new Map();
  embeddedFontAuthoredFamilies = new Map();
  resourceUsage = undefined;
}

async function openPresentation(
  request: Extract<RenderWorkerRequest, { kind: 'parse' }>,
  assertCurrent: () => void,
) {
  if (!request.source) {
    await host.ensureReady();
    assertCurrent();
  }
  slideLimitScale = request.resourcePolicy.internalLimitScale;
  rawParts = BoundedRawPartCache.forPackage(request.resourcePolicy.internalLimitScale);
  // Descriptors crossed the realm boundary: validate them as strictly as the
  // factories did (TypeError / font-source-limit reject the parse).
  const sources: readonly FontSourceDescriptor[] = request.fonts === undefined ? [] : assertFontSourceDescriptors(request.fonts);
  const loadedRenderers = await loadWorkerRenderers(request.renderers);
  assertCurrent();
  renderers = loadedRenderers;

  const bootstrap = await slidePull.run(() => executeArchiveFromNew(
    request, assertCurrent,
  ));
  assertCurrent();
  // Load-time resources belong to the parse failure channel. Complete embedded
  // extraction before preflight/publication, including a zero-slide deck, so a
  // rejected font read cannot outlive parse cleanup or publish a ready result.
  // Fetch the optional collector chunk while embedded fonts load.
  const collectorLoad = loadFontDemandCollector(sources.length > 0, request.regionalFormat);
  void collectorLoad.catch(() => undefined);
  const embedded = await loadEmbeddedFonts(bootstrap.embeddedFonts, getFontBytes, slideLimitScale);
  try {
    assertCurrent();
  } catch (error) {
    unregisterEmbeddedFonts(embedded.faces);
    throw error;
  }
  embeddedFontFaces = embedded.faces;
  embeddedFontAliases = embedded.aliases;
  embeddedFontAuthoredFamilies = embedded.authoredFamilies;
  cjkFallback = request.cjkFallback;
  regionalFormat = request.regionalFormat;
  // Font-source subset loading is library policy keyed to the slide model
  // alone, as in main mode. Registering an optional renderer does not widen it:
  // math runs and region maps yield 'all', chart labels are collected from the
  // chart model (core chart-paint-texts.ts), and TIFF decoding draws no text.
  const collectFontDemand = await collectorLoad;
  assertCurrent();
  preflightBuilder = new PresentationPreflightBuilder(bootstrap, { internalLimitScale: slideLimitScale, cjkFallback, collectFontDemand });
  slides = new PptxSlideRepository({
    slideCount: bootstrap.slideCount,
    maxCachedSlides: scaleInternalLimit(HARD_MAX_PPTX_CACHED_SLIDES, slideLimitScale),
    maxCachedStructuralBytes: scaleInternalLimit(HARD_MAX_PPTX_CACHED_SLIDE_PROJECTION_BYTES, slideLimitScale),
    loadSlide,
  });
  // Same demand and session as main mode, registered into self.fonts.
  if (sources.length > 0) fontSources = new FontSourceSession({ sources, ...fontResolverClient.sessionOptions });
  const session = fontSources;
  // Installed authored faces are probed in self.fonts before any source face
  // of a delta registers, and never demanded, exactly as in main mode.
  const installed = new PptxInstalledFamilies();
  if (request.progressiveLayout) {
    const ensureFonts = async (): Promise<void> => {
      if (!session) return;
      const demand = await installed.exclude(pptxFontDemand(
        preflightBuilder!.currentFontPreloadNames,
        preflightBuilder!.currentFontPreloadFacts,
        preflightBuilder!.currentFontPreloadDemandDelta,
        embedded.aliases,
      ));
      assertCurrent();
      await session.ensure(demand);
      assertCurrent();
    };
    for (let index = 0; index < bootstrap.slideCount; index += 1) {
      await slides.withSlide(index, () => undefined);
      assertCurrent();
      await ensureFonts();
      assertCurrent();
      availableSlideCount = index + 1;
      const slide = preflightBuilder.latestSlide;
      if (!slide) throw new Error(`PPTX progressive preflight lost slide ${index}`);
      wakeSlideAvailabilityWaiters();
      // Register before publishing so even an immediate host acknowledgement
      // cannot race past the checkpoint.
      const hostAcknowledgement = progressivePreflightGate.wait(request.id, availableSlideCount);
      post({
        kind: 'presentationLayoutPartial',
        forId: request.id,
        ...(index === 0 ? { bootstrap } : {}),
        availableSlides: availableSlideCount,
        slide,
        fontPreloadNames: preflightBuilder.currentFontPreloadNames,
        ...(preflightBuilder.latestPartFailure ? { partFailure: preflightBuilder.latestPartFailure } : {}),
        usage: resourceUsage,
      });
      await hostAcknowledgement;
      assertCurrent();
    }
    preflight = preflightBuilder.finish();
    presentationPartFailures = preflightBuilder.partFailures;
    preflightBuilder = null;
    fontsLoaded = Promise.resolve();
  } else {
    for (let index = 0; index < bootstrap.slideCount; index += 1) {
      await slides.withSlide(index, () => undefined);
      assertCurrent();
    }
    preflight = preflightBuilder.finish();
    presentationPartFailures = preflightBuilder.partFailures;
    preflightBuilder = null;
    availableSlideCount = bootstrap.slideCount;
    wakeSlideAvailabilityWaiters();
    fontsLoaded = (async () => {
      if (!session) return embedded.faces;
      const demand = await installed.exclude(pptxFontDemand(
        preflight.fontPreloadNames, preflight.fontPreloadFacts, preflight.fontPreloadDemand, embedded.aliases,
      ));
      assertCurrent();
      await session.ensure(demand);
      assertCurrent();
      return embedded.faces;
    })();
  }
  // Font-source subsets started by ordinary preflight must also settle before ready.
  await fontsLoaded;
  assertCurrent();
  return preflight;
}

function wakeSlideAvailabilityWaiters(): void {
  for (const resolve of slideAvailabilityWaiters) resolve();
  slideAvailabilityWaiters.clear();
}

async function waitForSlideAvailability(slideIndex: number): Promise<void> {
  if (presentationState === 'empty') throw new Error('No pptx loaded');
  while (slideIndex >= availableSlideCount && presentationState === 'opening') {
    await new Promise<void>((resolve) => slideAvailabilityWaiters.add(resolve));
  }
  if (presentationState === 'failed') throw new Error('PPTX progressive preflight failed');
  if (slideIndex >= availableSlideCount) {
    throw new Error(`Slide index ${slideIndex} out of range (count: ${availableSlideCount})`);
  }
}

function executeArchiveFromNew(
  request: Extract<RenderWorkerRequest, { kind: 'parse' }>,
  assertCurrent: () => void,
): PresentationBootstrap | Promise<PresentationBootstrap> {
  if (request.source) {
    const descriptor = request.source;
    return (async () => {
      if (!request.sourceOwnerUrl) throw new TypeError('PPTX source owner URL is missing');
      const { WorkerPresentationSourceOwner } = await import(/* @vite-ignore */ request.sourceOwnerUrl) as typeof import('./internal/worker-presentation-source.js');
      assertCurrent();
      source = new WorkerPresentationSourceOwner(host);
      sourceTableRowHeightRule = request.tableRowHeightRule;
      await source.openModelSource(new Uint8Array(request.buffer), descriptor, request.sourceTransfer, {
        resourcePolicy: request.resourcePolicy,
      });
      assertCurrent();
      return JSON.parse(new TextDecoder().decode(
        source.execute((archive) => archive.presentation_bootstrap()),
      )) as PresentationBootstrap;
    })();
  }
  const [maxEntry, maxTotal, maxEntries, internalLimitScale] = resourcePolicyForWasm(request.resourcePolicy);
  return host.run(() => {
    const archive = new PptxArchive(
      new Uint8Array(request.buffer), maxEntry, maxTotal, maxEntries, internalLimitScale,
    );
    host.setArchive(archive);
    return JSON.parse(new TextDecoder().decode(archive.presentation_bootstrap())) as PresentationBootstrap;
  });
}

const handleMessage = async (event: MessageEvent<RenderWorkerRequest | WorkerSvgDecodeResponse>) => {
  const request = event.data;
  if (isWorkerSvgDecodeResponse(request)) {
    svgDecodeClient.accept(request);
    return;
  }
  if (fontResolverClient.accept(request)) return;
  if (request.kind === 'init') {
    host.setWasmInput(decodeDataUrl(request.wasmUrl) ?? request.wasmUrl);
    return;
  }
  if (request.kind === 'continuePresentationPreflight') {
    progressivePreflightGate.continue(request.forId, request.availableSlides);
    return;
  }

  let parseGeneration: number | undefined;
  try {
    if (request.kind === 'parse') {
      reservePresentationParse();
      const dropping = dropPresentation();
      parseGeneration = generation;
      const assertCurrent = (): void => {
        if (generation !== parseGeneration) throw new Error('PPTX presentation was dropped');
      };
      await dropping;
      assertCurrent();
      const compact = await openPresentation(request, assertCurrent);
      assertCurrent();
      post({
        kind: 'presentationReady',
        id: request.id,
        preflight: compact,
        ...(presentationPartFailures.length === 0 ? {} : { partFailures: presentationPartFailures }),
        usage: resourceUsage,
      });
      presentationState = 'ready';
      return;
    }

    if (!source) await host.ensureReady();
    if ('slideIndex' in request) await waitForSlideAvailability(request.slideIndex);

    const compact = requirePreflight();
    await slidePull.run(() => executeArchive((archive) => archive.assert_healthy()));

    if (request.kind === 'renderSlide') {
      const officeFamilies = await requireSlides().withSlide(request.slideIndex, (slide) =>
        pptxSlideFaceFamilies(slide, compact.majorFont, compact.minorFont));
      await fontsLoaded;
      const officeInstalledFamilies = await installedFamiliesFor(officeFamilies);
      // A completed paint sends its table extents with its bitmap; the
      // window side keeps them with whatever accepts the bitmap
      // (table-hit-extents.ts). Runs collection records nothing.
      const extents: [number, TablePaintedExtent][] = [];
      let completed = false;
      const { bitmap, runs } = await requireSlides().withSlide(request.slideIndex, async (slide) => {
        await slidePull.run(() => executeArchive((archive) => archive.assert_healthy()));
        const { renderSlideWithEmbeddedFonts } = await rendererModule;
        // A caller-transferred surface keeps the caller's inherited canvas
        // language; a request without one keeps a local surface.
        const canvas = request.canvas ?? new OffscreenCanvas(1, 1);
        const runs: PptxTextRunInfo[] = [];
        // Metafile pictures paint their text with the served faces too, and
        // load the scalars it paints before they play.
        bindMetafileFontFamilies(getImage, fontSources?.loaded);
        bindMetafileFontDemand(getImage, fontSources ? metafileFontDemand(fontSources) : undefined);
        await renderSlideWithEmbeddedFonts(canvas, slide, compact.slideWidth, compact.slideHeight, {
          width: request.width,
          dpr: request.dpr,
          onTableExtent: (elementIndex, extent) => { extents.push([elementIndex, extent]); },
          onPaintComplete: () => { completed = true; },
          imageResources: request.imageResources,
          defaultTextColor: compact.defaultTextColor,
          // A model source's slides have no proven parsed colour chain.
          parsedTextChain: source === undefined,
          loneTabAtLeftStop: source === undefined,
          tableRowHeightRule: source !== undefined ? sourceTableRowHeightRule : undefined,
          // One-column table cells apply to the PPTX parser input only.
          tableCellTextColumns: source === undefined ? 'single' : undefined,
          cjkFallback,
          majorFont: compact.majorFont,
          minorFont: compact.minorFont,
          hlinkColor: compact.hlinkColor,
          embeddedFontAliases,
          embeddedFontAuthoredFamilies,
          officeInstalledFamilies,
          fontSources: fontSources?.loaded,
          symbolFaces,
          fetchMedia: getMedia,
          fetchImage: getImage,
          svgDecoder: svgDecodeClient.decode,
          skipMediaControls: request.skipMediaControls,
          dim: request.dim,
          ...(request.errorPlaceholderText === undefined ? {} : { errorPlaceholderText: request.errorPlaceholderText }),
          math: renderers.math,
          threeD: renderers.threeD,
          regionMap: renderers.regionMap,
          chartEx: renderers.chartEx,
          regionalFormat,
          tiff: renderers.tiff,
        }, (run) => runs.push(run));
        return { bitmap: canvas.transferToImageBitmap(), runs };
      });
      postOwnedImageBitmap(post, {
        kind: 'slideRendered', id: request.id, bitmap, runs,
        ...(completed ? { tableExtents: extents } : {}),
      });
      return;
    }

    if (request.kind === 'collectRuns') {
      const officeFamilies = await requireSlides().withSlide(request.slideIndex, (slide) =>
        pptxSlideFaceFamilies(slide, compact.majorFont, compact.minorFont));
      await fontsLoaded;
      const officeInstalledFamilies = await installedFamiliesFor(officeFamilies);
      const runs = await requireSlides().withSlide(request.slideIndex, async (slide) => {
        await slidePull.run(() => executeArchive((archive) => archive.assert_healthy()));
        const { renderSlideWithEmbeddedFonts } = await rendererModule;
        const canvas = request.canvas ?? new OffscreenCanvas(1, 1);
        const runs: PptxTextRunInfo[] = [];
        // Metafile pictures paint their text with the served faces too, and
        // load the scalars it paints before they play.
        bindMetafileFontFamilies(getImage, fontSources?.loaded);
        bindMetafileFontDemand(getImage, fontSources ? metafileFontDemand(fontSources) : undefined);
        await renderSlideWithEmbeddedFonts(canvas, slide, compact.slideWidth, compact.slideHeight, {
          width: request.width,
          defaultTextColor: compact.defaultTextColor,
          // A model source's slides have no proven parsed colour chain.
          parsedTextChain: source === undefined,
          loneTabAtLeftStop: source === undefined,
          tableRowHeightRule: source !== undefined ? sourceTableRowHeightRule : undefined,
          // One-column table cells apply to the PPTX parser input only.
          tableCellTextColumns: source === undefined ? 'single' : undefined,
          cjkFallback,
          majorFont: compact.majorFont,
          minorFont: compact.minorFont,
          hlinkColor: compact.hlinkColor,
          embeddedFontAliases,
          embeddedFontAuthoredFamilies,
          officeInstalledFamilies,
          fontSources: fontSources?.loaded,
          symbolFaces,
          fetchMedia: getMedia,
          fetchImage: getImage,
          svgDecoder: svgDecodeClient.decode,
          math: renderers.math,
          threeD: renderers.threeD,
          regionMap: renderers.regionMap,
          chartEx: renderers.chartEx,
          regionalFormat,
          tiff: renderers.tiff,
        }, (run) => runs.push(run));
        return runs;
      });
      post({ kind: 'runsCollected', id: request.id, runs });
      return;
    }

    if (request.kind === 'hitTestElement') {
      // Grown tables are hit by the render the caller shows, whose extents
      // the request carries; without them, by their authored frames.
      const context = await requireSlides().withSlide(request.slideIndex, (slide) =>
        hitTestPptxSlideContext(request.slideIndex, slide, request.point, request.options,
          request.tableExtents ? new Map(request.tableExtents) : undefined));
      post({ kind: 'elementHit', id: request.id, context });
      return;
    }

    if (request.kind === 'resolveElementBounds') {
      const bounds = await requireSlides().withSlide(request.slideIndex, (slide) =>
        findPptxElementBoundsByIds(slide, request.elementIds));
      post({ kind: 'elementBoundsResolved', id: request.id, bounds });
      return;
    }

    if (request.kind === 'findPlaces') {
      const elements = await requireSlides().withSlide(request.slideIndex, (slide) =>
        findPptxPlacedElements(slide, request.shapeIds));
      post({ kind: 'placesFound', id: request.id, elements });
      return;
    }

    if (request.kind === 'collectElements') {
      const contexts = await requireSlides().withSlide(request.slideIndex, (slide) =>
        collectPptxSlideElementContexts(request.slideIndex, slide, request.options));
      post({ kind: 'elementsCollected', id: request.id, contexts });
      return;
    }

    if (request.kind === 'extractMedia') {
      const bytes = await (await getMedia(request.path)).arrayBuffer();
      post({ kind: 'mediaExtracted', id: request.id, bytes }, [bytes]);
      return;
    }

    if (request.kind === 'extractImage') {
      const mimeType = findPreflightMimeType(compact, request.path);
      const bytes = await (await getImage(request.path, mimeType)).arrayBuffer();
      post({ kind: 'imageExtracted', id: request.id, bytes }, [bytes]);
      return;
    }
    if (request.kind === 'extractFont') {
      const font = await getFontBytes(request.path);
      const bytes = source
        ? source.copyBytes(font)
        : font.buffer as ArrayBuffer;
      post({ kind: 'fontExtracted', id: request.id, bytes }, [bytes]);
      return;
    }
    if (request.kind === 'resourceUsage') {
      const bytes = source ? source.resourceUsage() : host.run(() => host.archive?.resource_usage());
      const usage = bytes === undefined ? undefined : decodeOoxmlResourceUsage(bytes);
      post({ kind: 'resourceUsage', id: request.id, usage });
      return;
    }

    if (request.kind === 'toMarkdown') {
      const markdown = await slidePull.run(() => source ? source.toMarkdown() : host.run(() => host.archive!.to_markdown()));
      post({ kind: 'markdownRendered', id: request.id, markdown });
    }
  } catch (error) {
    if (parseGeneration === generation) {
      presentationState = 'failed';
      wakeSlideAvailabilityWaiters();
      try { source?.closeModelSource(); } catch {}
      releaseOfficeFonts();
      unregisterEmbeddedFonts(embeddedFontFaces);
      embeddedFontFaces = [];
      fontSources?.release();
      fontSources = null;
      fontResolverClient.reset();
      rawParts.clear();
      try { host.run(() => host.disposeArchive()); } catch {}
      progressivePreflightGate.reset();
      slides?.clear();
      slides = null;
      preflight = null;
      preflightBuilder = null;
      presentationPartFailures = [];
    }
    try {
      post({ kind: 'error', id: request.id, ...serializeWorkerError(error) });
    } catch {
      // The worker response channel is unavailable; local cleanup already ran.
    }
  }
};

// A destroyed owner's worker is reset and offered to the next presentation
// (core recycling-pool.ts). The worker owns one presentation parse at a time:
// the reset fails what still runs for the old one ('failed' ends availability
// waits), drops it, and leaves the worker 'empty' for the next parse.
const activity = new WorkerActivity();
// Returns the handler's promise for in-process callers (tests); a Worker
// ignores it.
self.onmessage = (event: MessageEvent): Promise<unknown> => {
  const message: unknown = event.data;
  if (isWorkerRecycleRequest(message)) {
    return answerWorkerRecycle(message, {
      hosts: [host],
      activity,
      reset: async () => {
        // The renderer imports started with the realm; a pending one could
        // still fail after the next owner took the worker. Settle them first
        // (the pool's deadline bounds a stalled import), so a failure has
        // vetoed reuse before this answer.
        await Promise.allSettled([rendererModule]);
        // Rejects SVG decodes the old document still awaits; a late reply
        // finds no waiter and its bitmap is closed (decode ids never repeat).
        svgDecodeClient.dispose();
        // Rendering binds this document's font session to the module-level
        // image getter; the next owner must not inherit it.
        bindMetafileFontFamilies(getImage, undefined);
        bindMetafileFontDemand(getImage, undefined);
        presentationState = 'failed';
        await dropPresentation();
        source?.closeModelSource();
        source = undefined;
        host.run(() => host.disposeArchive());
        slideLimitScale = 1;
        presentationState = 'empty';
      },
      post: rawPost,
    });
  }
  return activity.run(() => handleMessage(event));
};
