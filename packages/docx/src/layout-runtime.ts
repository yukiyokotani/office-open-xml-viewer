import { finalViewMathResources, finalViewSourceOf } from './layout/final-view-source.js';
import { restoreCanvasLanguage, selectCanvasLanguage } from '@silurus/ooxml-core/internal/canvas-language';
import { cjkLangFromCharset, type CjkLang } from '@silurus/ooxml-core';
import {
  activeFontSet,
  createReferenceAdvanceContext,
  createTextAdvancePlanner,
  isHTMLCanvas,
  withReferenceAdvances,
  withVertFeatureCanvasScope,
  bindVertAliasSession,
  type ReferenceFontState,
} from '@silurus/ooxml-core';
import { fontTableFact as fontTableCharset } from './line-breaker/font-routes.js';
import type { DocxDocumentModel } from './types.js';
import type { FontSubstitution } from '@silurus/ooxml-core/internal/font-sources';
import type { LoadedEmbeddedFontRoute } from './embedded-fonts.js';
import type { ResolvedFontMetric } from './layout/text.js';
import { snapshotFontMetrics } from './layout/text.js';
import type { NativeRouteLineMetric } from './layout/font-service.js';
import { fontFamilyAlternates } from './font-alt-names.js';
import type { MathLayoutResource } from './layout/resources.js';
import type { BodyLayoutKernel } from './layout/body-layout-kernel.js';
import type { LayoutServices } from './layout/types.js';
import type {
  MeasurementTextContext,
  VerticalGlyphMeasurementService,
} from './layout/measurement-capabilities.js';
import {
  createProductionBodyLayoutRuntime,
} from './layout/production-body-layout.js';
import {
  createProductionLayoutServices,
  createProductionTextLayoutService,
  documentFamilyLineClasses,
} from './layout/production-services.js';
import {
  admitDocxNativeRouteLines,
  docxNativeRouteRequests,
  measureDocxNativeRouteLines,
  type DocxNativeRouteRequest,
} from './native-route-line-metrics.js';
import {
  isLayoutSourceStore,
  type LayoutSourceStore,
} from './layout/layout-source-store.js';
import { layoutSourceStore } from './layout-source-model-adapter.js';
import {
  planVerticalRunWithCapability,
  verticalRunInkExtraPx, type VerticalMeasureMemo,
  verticalVertGlyphReachable,
} from './vertical-text.js';
import { attachReloadParagraphSession, type ReloadParagraphSession } from './layout/reload-paragraph-cache.js';
import {
  attachBodyLayoutKernel,
  attachFinalViewServices,
  attachLayoutSourceStore,
  attachLayoutLimitScale,
  attachTextAdvancePlanner,
  attachVertAliasSession,
} from './layout/runtime-state.js';

/** Reference-advance probe clusters (core reference-advances.ts): Latin
 * letters and a digit of differing widths, plus the kana and ideograph probes
 * layout already measures. All are in line-layout.ts LAYOUT_SYNTHESIZED_SCALARS, so
 * finite font demand covers them and probing loads no extra font subset. */
export const TEXT_ADVANCE_PROBE_CLUSTERS = Object.freeze(['a', 'e', 'm', 'W', '0', '\u3042', '\u4E00']);

function createConcreteBodyLayoutKernel(
  source: LayoutSourceStore,
  measureContext: MeasurementTextContext | null,
  resolvedLocalFonts: Readonly<Record<string, ResolvedFontMetric>>,
  cjkFallback?: CjkLang,
): BodyLayoutKernel {
  return createProductionBodyLayoutRuntime(
    source,
    measureContext,
    resolvedLocalFonts,
    cjkFallback,
  ).kernel;
}

function layoutCjkFallback(source: LayoutSourceStore, requested: CjkLang | undefined): CjkLang | undefined {
  // Text script evidence, then the theme faces' fontTable charsets
  // (§17.8.3.2), then the caller's fallback; never a face name.
  const charset = (family: string | null | undefined) => family
    ? cjkLangFromCharset(fontTableCharset(source.fontFamilyCharsets, family)) : null;
  return source.fonts.scriptCjkLanguage
    ?? charset(source.fonts.majorFamily) ?? charset(source.fonts.minorFamily) ?? requested;
}

/** Every native route family list that {@link createLayoutServices} can
 * request for this document (native-route-line-metrics.ts), resolved through
 * the production text service itself. A native route's family list depends
 * only on the authored family, the document's family facts, language, script
 * slot, generic family, CJK fallback and the optional-substitute policy, never
 * on which resources load: a loaded resource only turns a tuple into a
 * registered route. So the service is built without any resource inventory,
 * which makes every tuple native, and the result is the complete set of
 * native lists before any font is loaded. Lists that later resolve to a
 * registered or installed route are measured but never looked up. */
export function nativeRouteLineRequests(
  input: DocxDocumentModel | LayoutSourceStore,
  model: DocxDocumentModel,
  options: Readonly<{ fontSubstitutes?: readonly FontSubstitution[]; cjkFallback?: CjkLang }> = {},
): DocxNativeRouteRequest[] {
  const source = isLayoutSourceStore(input) ? input : layoutSourceStore(input);
  const service = (familiesLocated: boolean) => createProductionTextLayoutService(source, {
    fontSubstitutes: options.fontSubstitutes,
    cjkFallback: layoutCjkFallback(source, options.cjkFallback),
    measureContext: null,
    fontSet: null,
    familiesLocated,
  });
  // A family with §17.8.3.1 alternate names has two native lists: with the
  // alternates while it is not located, without them once the host proves
  // it installed. Which one layout requests is known only after this
  // enumeration, so both are requested, for those families only.
  const altNames = source.fonts.familyAltNames;
  const text = service(false);
  // A source with another producer's line boxes (plain or LibreOffice) keeps
  // them: WORD_UNRECORDED_FACE_LINE_CLASS does not apply to it.
  const classes = text.plainLineBoxes || text.libreOfficeLineBoxes ? undefined : documentFamilyLineClasses(source);
  return docxNativeRouteRequests(model, text, altNames && {
    text: service(true),
    applies: (family) => fontFamilyAlternates(altNames, family).length > 0,
  // The parsers hand an alternate name without a record that of the font that
  // names it, which may be of the other class: its installed face decides.
  }, (family) => !classes ? [] : [
    ...(classes.has(family.toLowerCase()) ? [] : [family]),
    ...(altNames ? fontFamilyAlternates(altNames, family) : []),
  ]);
}

/** Main-thread preparation: enumerate, measure and admit in this realm. The
 * returned sentinel faces belong in the document's release list; they judge
 * glyph ownership while this realm lays out. */
export async function prepareMainThreadNativeRouteMetrics(
  input: LayoutSourceStore,
  model: DocxDocumentModel,
  options: Readonly<{ fontSubstitutes?: readonly FontSubstitution[]; cjkFallback?: CjkLang }> = {},
): Promise<{ nativeRouteMetrics?: Record<string, NativeRouteLineMetric>; faces: FontFace[] }> {
  const measured = await measureDocxNativeRouteLines(nativeRouteLineRequests(input, model, options), true);
  return measured.faces.length > 0
    ? { nativeRouteMetrics: admitDocxNativeRouteLines(measured.lines, activeFontSet()), faces: measured.faces }
    : { faces: [] };
}

export function createLayoutServices(
  input: DocxDocumentModel | LayoutSourceStore,
  options: {
    readonly internalLimitScale?: number;
    readonly localMetrics?: Readonly<Record<string, ResolvedFontMetric>>;
    readonly fontMetrics?: Readonly<Record<string, ResolvedFontMetric>>;
    readonly fontSubstitutes?: readonly FontSubstitution[];
    readonly cjkFallback?: CjkLang;
    readonly mathResources?: readonly MathLayoutResource[];
    readonly mathDrawables?: ReadonlyMap<string, CanvasImageSource>;
    readonly measureContext?: CanvasRenderingContext2D | OffscreenCanvasRenderingContext2D | null;
    /** {@link measureContext} was made for these services alone: nothing
     * else measures or paints with it (a render worker's measuring canvas). */
    readonly exclusiveMeasureContext?: boolean;
    /** The run-language oracle already built on {@link measureContext} (a
     * render worker decides admission with it); otherwise the text service
     * builds its own. */
    readonly namedFamilyOracle?: import('@silurus/ooxml-core').NamedFamilyOracle;
    /** The factory that made {@link measureContext}'s canvas, when the caller
     * owns one (a Node session): symbol colour probes allocate their scratch
     * canvas through it, on the backend that measures and paints. */
    readonly createCanvas?: import('@silurus/ooxml-core').SymbolProbeCanvasFactory;
    readonly embeddedRoutes?: readonly LoadedEmbeddedFontRoute[];
    readonly sourceFonts?: import('./source-font-metrics.js').DocxSourceFonts;
    /** Measured served/application face lines (served-face-lines.ts). */
    readonly servedFaceLines?: import('./served-face-lines.js').PreparedServedFaceLines;
    readonly installedSubstituteFamilies?: readonly string[];
    readonly installedFamilies?: readonly string[];
    readonly allowFootnoteContinuation?: boolean;
    /** Admitted native route lines (native-route-line-metrics.ts). */
    readonly nativeRouteMetrics?: Readonly<Record<string, NativeRouteLineMetric>>;
    /** The document's OpenType `vert` alias session, where it has one
     * (vert-feature-alias-load.ts). It is bound to the measuring canvas, and
     * retained paint binds it to each page's paint surface. */
    readonly vertAliases?: import('@silurus/ooxml-core').VertAliasSession;
    /** The document takes part in the realm's reuse of paragraph measurements
     * (layout/reload-paragraph-cache.ts); whoever sets it releases it. */
    readonly reuseParagraphsAcrossLoads?: boolean;
  } = {},
): LayoutServices {
  const markupSource = isLayoutSourceStore(input) ? input : layoutSourceStore(input);
  // Main-thread layout must use an element-backed canvas when one is available:
  // OpenType `vert` of faces the library did not register (installed, generic,
  // fallback) is selected only through the canvas element's CSS feature state,
  // which an OffscreenCanvas lacks (vertical-render-capability.ts). Workers
  // have no `document`, so they retain the deterministic Offscreen fallback.
  const canvasContext = options.measureContext ?? (() => {
    if (typeof document !== 'undefined') {
      const mainThreadContext = document.createElement('canvas').getContext('2d');
      if (mainThreadContext !== null) return mainThreadContext;
    }
    return typeof OffscreenCanvas !== 'undefined'
      ? new OffscreenCanvas(1, 1).getContext('2d')
      : null;
  })();
  if (options.vertAliases && canvasContext?.canvas) {
    bindVertAliasSession(canvasContext.canvas, options.vertAliases);
  }
  // Canvas may grid-fit small sizes (core reference-advances.ts): one planner
  // per measuring context decides, per font shorthand, whether text is
  // measured at its own size or at the reference em under a linear scale.
  // Every layout consumer measures through the same view, and retained paint
  // reads the same planner's decisions, so layout and glyphs agree.
  let hasLang: boolean | undefined;
  const engineHasLang = () => hasLang ??= canvasContext !== null && 'lang' in canvasContext;
  // Assigning a Canvas `lang` re-resolves the context's font, and measurers
  // select a run's language and restore the previous one around every
  // measurement: text in one document language (a docDefaults w:lang is on
  // nearly every document) would pay two assignments per measurement. On a
  // context only these services use, the measuring view below keeps the
  // language its callers selected (`selectedLang`) and assigns it to the
  // context only when the context next measures: a measurement, a planner
  // probe (core reference-advances.ts) or vertical planning. Every
  // measurement still runs in exactly the language selected for it, and a
  // document without languages never selects one, so it neither reads nor
  // writes the context's language. A caller's own context (one that may
  // also paint) is assigned at once, as callers select.
  const deferLang = canvasContext !== null
    && (options.measureContext == null || options.exclusiveMeasureContext === true);
  let selectedLang: string | undefined;
  // The language last assigned to the context. Only applyLang assigns it
  // while deferring (vertical planning restores what it selects), so the
  // context is never read back.
  let appliedLang: string | undefined;
  const applyLang = () => {
    if (selectedLang === undefined || selectedLang === appliedLang) return;
    (canvasContext as unknown as { lang: string }).lang = selectedLang;
    appliedLang = selectedLang;
  };
  const planner = canvasContext === null
    ? null
    : createTextAdvancePlanner(canvasContext, { probeClusters: TEXT_ADVANCE_PROBE_CLUSTERS });
  let reloadParagraphs: ReloadParagraphSession | undefined;
  // A planner probe measures the context in its current language.
  const advancePlanner = planner === null || !deferLang ? planner : Object.freeze({
    planned: (font: string) => planner.planned(font),
    plan: (font: string) => {
      if (planner.planned(font) === undefined) applyLang();
      const plan = planner.plan(font);
      if (plan) reloadParagraphs?.noteReferenceFont(font);
      return plan;
    },
  });
  const measured = canvasContext === null || advancePlanner === null
    ? null
    : createReferenceAdvanceContext(canvasContext, advancePlanner);
  // The same view, typed as the concrete context, for vertical planning.
  const verticalContext = canvasContext === null || measured === null
    ? null
    : withReferenceAdvances(canvasContext, measured);
  const context: MeasurementTextContext | null = canvasContext === null || measured === null
    ? null
    : Object.freeze(Object.defineProperties({
        get textAlign() { return canvasContext.textAlign; },
        set textAlign(value: CanvasTextAlign | undefined) { if (value !== undefined) canvasContext.textAlign = value; },
        get direction() { return canvasContext.direction; },
        set direction(value: CanvasDirection | undefined) { if (value !== undefined) canvasContext.direction = value; },
        get font() { return measured.font; },
        set font(value: string) { measured.font = value; },
        saveFont() { return measured.saveFont(); },
        restoreFont(state: ReferenceFontState) { measured.restoreFont(state); },
        get letterSpacing() { return measured.letterSpacing; },
        set letterSpacing(value: string) { measured.letterSpacing = value; },
        get fontKerning() { return canvasContext.fontKerning; },
        set fontKerning(value: CanvasFontKerning) { canvasContext.fontKerning = value; },
        measureText(text: string) {
          applyLang();
          return measured.measureText(text);
        },
      }, {
        // Canvas `lang` (language-specific glyphs), forwarded only where the
        // engine has it. The engine is asked on first use, never at creation:
        // untagged text selects no language, so its measurement reads and
        // writes none of the caller context's language state. An engine
        // without the attribute reads as no language and ignores writes.
        lang: {
          get: () => !engineHasLang() ? undefined
            : selectedLang ?? (canvasContext as unknown as { lang: string }).lang,
          set: (value: string) => {
            if (!engineHasLang()) return;
            if (deferLang) selectedLang = value;
            else (canvasContext as unknown as { lang: string }).lang = value;
          },
          enumerable: true,
        },
      }));
  const canvasElement = canvasContext?.canvas as HTMLCanvasElement | undefined;
  const ownerCanvasConstructor =
    canvasElement?.ownerDocument?.defaultView?.HTMLCanvasElement;
  const hasDomVerticalProbe = canvasContext !== null
    && (
      (
        typeof ownerCanvasConstructor === 'function'
        && canvasElement instanceof ownerCanvasConstructor
      )
      || (
        typeof HTMLCanvasElement !== 'undefined'
        && canvasElement instanceof HTMLCanvasElement
      )
    );
  // One memo per text state. These services measure with the faces settled
  // before layout, as the shaping caches do. The state is read from the
  // context as it is about to measure, never from what these services last
  // set: line breaking measures through the same context and sets its font.
  // (The measuring view's font and spacing are named too: it may measure at a
  // reference em.) A caller's own context may carry a language no one here
  // selected, and untagged text never reads one, so it is not kept there,
  // unless the engine has no canvas language (Node).
  const verticalMemos = new Map<string, VerticalMeasureMemo>();
  const verticalMemo = (lang: string | undefined): VerticalMeasureMemo | undefined => {
    if (lang === undefined && !deferLang && engineHasLang()) return undefined;
    const { font, fontKerning, letterSpacing } = canvasContext!;
    const key = [font, measured!.font, fontKerning, letterSpacing, measured!.letterSpacing, lang ?? selectedLang].join('|');
    let memo = verticalMemos.get(key);
    if (!memo) {
      if (verticalMemos.size >= 256) verticalMemos.clear();
      verticalMemos.set(key, memo = new Map());
    }
    return memo;
  };
  const verticalGlyphMeasurement: VerticalGlyphMeasurementService = Object.freeze({
    fingerprint: canvasContext === null
      ? 'vertical-glyph-measurement:deterministic-v1'
      : hasDomVerticalProbe
        ? 'vertical-glyph-measurement:dom-vert-probe-v3'
        : 'vertical-glyph-measurement:no-dom-vert-probe-v2',
    measureRunInkExtra(text: string, lang?: string): number {
      if (canvasContext === null || verticalContext === null) {
        throw new Error('Vertical glyph measurement requires a concrete text context');
      }
      applyLang();
      return withVertFeatureCanvasScope(
        canvasContext,
        () => verticalRunInkExtraPx(
          verticalContext, text, lang, verticalMemo(lang),
        ),
      );
    },
    planRun(input: Parameters<VerticalGlyphMeasurementService['planRun']>[0]) {
      if (canvasContext === null || verticalContext === null) {
        throw new Error('Vertical glyph planning requires a concrete text context');
      }
      applyLang();
      // The vertical planner measures through the same reference-advance view
      // as horizontal acquisition (its `vert` toggles re-assign the logical
      // font, which re-applies the planned reference em).
      const view = verticalContext;
      return withVertFeatureCanvasScope(canvasContext, () => {
        const previousFont = view.font;
        const previousKerning = canvasContext.fontKerning;
        view.font = input.font;
        canvasContext.fontKerning = input.fontKerning;
        // An untagged run neither selects nor restores a language.
        const previousLang = input.lang === undefined
          ? undefined : selectCanvasLanguage(canvasContext, input.lang);
        try {
          return planVerticalRunWithCapability(
            view,
            input.text,
            input.fontSizePt,
            input.letterSpacingPt,
            input.charScale,
            input.growTrRotateInk,
            (cp) => verticalVertGlyphReachable(view, cp, input.lang),
            input.writingMode,
            input.characterGridDeltaPt,
            input.characterAdjustmentPt,
            input.turned,
            input.turnedCenterPt,
            verticalMemo(input.lang),
          );
        } finally {
          if (previousLang !== undefined) restoreCanvasLanguage(canvasContext, previousLang);
          view.font = previousFont;
          canvasContext.fontKerning = previousKerning;
        }
      });
    },
  });
  const localMetrics = snapshotFontMetrics(options.localMetrics);
  const inputFontMetrics = snapshotFontMetrics({
    ...localMetrics,
    ...options.fontMetrics,
  });
  const cjkFallback = layoutCjkFallback(markupSource, options.cjkFallback);
  const finalView = finalViewSourceOf(markupSource);
  const createViewServices = (
    source: LayoutSourceStore,
    math?: ReturnType<typeof finalViewMathResources>,
  ): LayoutServices => {
    const services = createProductionLayoutServices(source, {
      ...options,
      ...math,
      cjkFallback,
      localMetrics,
      fontMetrics: inputFontMetrics,
      measureContext: context,
      ...(advancePlanner ? { textAdvancePlanner: advancePlanner } : {}),
      symbolProbeOwner: canvasContext,
      ...(options.namedFamilyOracle ? { namedFamilyOracle: options.namedFamilyOracle } : {}),
      ...(options.createCanvas ? { symbolProbeCanvas: options.createCanvas } : {}),
      // A caller canvas may belong to a popup/iframe. CSS face admission must
      // inspect the FontFaceSet that also shapes this context's glyphs.
      fontSet: (isHTMLCanvas(canvasElement) ? canvasElement.ownerDocument?.fonts : undefined)
        ?? activeFontSet(),
      verticalGlyphMeasurement,
    });
    const fontSet = activeFontSet();
    // A served font has a private family name per document, which is part of
    // the kept text: no other document could use it. A document with a final
    // view of its own has two text services on this one context, and a session
    // belongs to one.
    if (options.reuseParagraphsAcrossLoads && !finalView && deferLang && context && advancePlanner && fontSet
      && !options.vertAliases && !options.sourceFonts?.loaded.families.size) {
      reloadParagraphs = attachReloadParagraphSession({
        text: services.text,
        measureContext: context,
        fonts: fontSet,
        ambient: () => [typeof document === 'undefined' ? undefined : document.documentElement?.lang,
          globalThis.devicePixelRatio],
        serviceFacts: [services.verticalGlyphFingerprint, services.allowFootnoteContinuation, options.internalLimitScale],
        usesReferenceEm: (font) => advancePlanner.plan(font) !== null,
      });
    }
    // Body layout and text measurement share one immutable resource snapshot,
    // including caller-supplied or decoded embedded font metrics.
    const fontMetrics = services.text.fontMetrics ?? inputFontMetrics;
    attachLayoutSourceStore(services, source);
    attachLayoutLimitScale(services, options.internalLimitScale ?? 1);
    if (advancePlanner !== null) attachTextAdvancePlanner(services, advancePlanner);
    if (options.vertAliases) attachVertAliasSession(services, options.vertAliases);
    attachBodyLayoutKernel(
      services,
      createConcreteBodyLayoutKernel(
        source,
        context,
        fontMetrics,
        cjkFallback,
      ),
    );
    return services;
  };
  const services = createViewServices(markupSource);
  if (finalView) {
    attachFinalViewServices(services, createViewServices(finalView, options.mathResources
      && finalViewMathResources(markupSource, finalView, options.mathResources, options.mathDrawables)));
  }
  return services;
}
