import { acquireCanvasGlyphContours } from '../native-glyph-contours.js';
import { attestEngineOwnedServiceComponent } from './plain-data.js';
import { restoreCanvasLanguage, selectCanvasLanguage } from '@silurus/ooxml-core/internal/canvas-language';
import { type CjkLang, preloadClassicChartRenderer } from '@silurus/ooxml-core';
import {
  fontFamilyKey,
  type FontSubstitution,
} from '@silurus/ooxml-core/internal/font-sources';
import {
  activeFontSet,
  canvasFontString,
  createSymbolFaceOracle,
  createNamedFamilyOracle,
  farEastClassFromCharset,
  farEastClassFromCodePages,
  weightedAverageCharWidth,
} from '@silurus/ooxml-core';
import type { ResolvedFontMetric } from '@silurus/ooxml-core';
import type { FontSubstituteScript } from '@silurus/ooxml-core';
import { ownValue } from '@silurus/ooxml-core/internal/own-key';
import { scriptScopedSubstitutedFamilies } from '../font-substitution-scope.js';
import { fontFaceWeightCovers } from '../served-face-lines.js';
import { appFontResourceIdentity, sourceFontLineMetrics, sourceFontResourceIdentity } from '../source-font-metrics.js';
import type { PreparedServedFaceLines } from '../served-face-lines.js';
import type { LoadedEmbeddedFontRoute } from '../embedded-fonts.js';
import { normalizeFontFamilyStack } from '../line-layout.js';
import { fontFamilyAlternates } from '../font-alt-names.js';
import type { LayoutSourceStore } from './layout-source-store.js';
import { createFontResolver, type FontInventoryFace, type NativeRouteLineMetric } from './font-service.js';
import type {
  MeasurementTextContext,
  VerticalGlyphMeasurementService,
} from './measurement-capabilities.js';
import {
  createImageMetadataService,
  createMathMetadataService,
  mathResourceKey,
  type MathLayoutResource,
} from './resources.js';
import { mathDrawingKeys } from './math-drawings.js';
import {
  attachPaintResourceRegistry,
  attachPrivateResourceLookup,
  attachVerticalGlyphMeasurementService,
} from './runtime-state.js';
import {
  classifyDocxFontGeneric,
  createTextLayoutService,
  nativeVisiblePrefixMatches,
  snapshotFontMetrics,
  type GlyphMeasureRequest,
  type TextLayoutService,
} from './text.js';
import type { LayoutServices } from './types.js';

export interface LoadedFontFaceRecord {
  readonly family: string;
  readonly status: string;
  readonly style: string;
  readonly weight: string;
}

export interface ProductionLayoutServiceOptions {
  readonly allowFootnoteContinuation?: boolean;
  readonly localMetrics?: Readonly<Record<string, ResolvedFontMetric>>;
  readonly fontMetrics?: Readonly<Record<string, ResolvedFontMetric>>;
  /** Substitutions declared by the configured font sources
   * (`LoadOptions.fonts`), in option order. Their script scopes delimit scoped
   * substitution whether or not a face has loaded (native route enumeration
   * runs before any font loads). Absent: no font source. */
  readonly fontSubstitutes?: readonly FontSubstitution[];
  readonly cjkFallback?: CjkLang;
  readonly mathResources?: readonly MathLayoutResource[];
  readonly mathDrawables?: ReadonlyMap<string, CanvasImageSource>;
  readonly measureContext: MeasurementTextContext | null;
  /** The 2D context behind {@link measureContext}: symbol-face colour probes
   * draw on a scratch canvas of its realm (core symbol-face.ts). */
  readonly symbolProbeOwner?: unknown;
  /** Run-language oracle built on the measuring context by the caller. */
  readonly namedFamilyOracle?: import('@silurus/ooxml-core').NamedFamilyOracle;
  /** The canvas factory of the measuring/painting backend, for those
   * probes (a Node session's canvas factory). */
  readonly symbolProbeCanvas?: import('@silurus/ooxml-core').SymbolProbeCanvasFactory;
  /** Native route enumeration only: build every family list as for a family
   * that was located, without its §17.8.3.1 alternate names. Enumeration
   * runs before the host's installed families are known, so it takes the
   * lists of both outcomes (layout-runtime.ts nativeRouteLineRequests). */
  readonly familiesLocated?: boolean;
  /** FontFaceSet of the measuring canvas, including foreign DOM realms. */
  readonly fontSet?: FontFaceSet | null;
  readonly verticalGlyphMeasurement: VerticalGlyphMeasurementService;
  /** The reference-advance planner of {@link measureContext} (core
   * reference-advances.ts): glyph contour acquisition rasterizes with the
   * same em as measurement. Absent: contours rasterize at the request size. */
  readonly textAdvancePlanner?: import('@silurus/ooxml-core').TextAdvancePlanner;
  /** Exact registrations returned by the DOCX loader. */
  readonly embeddedRoutes?: readonly LoadedEmbeddedFontRoute[];
  /** Faces the font sources loaded for this document (`font-source-load.ts`):
   * the demanded names in demand order and the session snapshot. */
  readonly sourceFonts?: import('../source-font-metrics.js').DocxSourceFonts;
  /** Measured normal lines of served faces without readable tables and of
   * application-registered faces (served-face-lines.ts). */
  readonly servedFaceLines?: PreparedServedFaceLines;
  /** Normalized families whose authored face is installed; they are never
   * routed to a different-family substitute (`docxFontFamilyPlan`). */
  readonly installedSubstituteFamilies?: readonly string[];
  /** Normalized authored families the family presence probe found installed. */
  readonly installedFamilies?: readonly string[];
  /** Admitted native route lines (native-route-line-metrics.ts). */
  readonly nativeRouteMetrics?: Readonly<Record<string, NativeRouteLineMetric>>;
}

/** Families with a script-scoped visual substitute (core
 * substitute-script.ts) among the substitutions the configured sources
 * declare. For each such family, the faces kept off its text outside the
 * script: its own scoped substitutes, plus the other faces declared as visual
 * substitutes of that script (the library's Arabic route tail lists them, and
 * their Latin is no authored face), but never the family itself. Substitution
 * relationships are keyed per authored family: being the target of another
 * family's substitution never scopes a family out of its own route. An
 * installed authored face is never substituted, so it is not scoped either.
 * These declarations delimit proof, not slot overrides: the resolver permits
 * an override only when a loaded scoped substitute wins the exact resource
 * tuple, after embedded, local and authored CSS inventory precedence. */
function docxScriptScopedFamilies(
  substitutions: readonly FontSubstitution[],
  installed: readonly string[],
): Record<string, { script: FontSubstituteScript; substituteFamilies: string[] }> {
  const scoped = scriptScopedSubstitutedFamilies(substitutions);
  return Object.fromEntries([...scoped]
    .filter(([key]) => !installed.includes(key))
    .map(([key, script]) => [key, {
      script,
      substituteFamilies: [...new Set(substitutions
        .filter((substitution) => substitution.script === script && fontFamilyKey(substitution.use) !== key)
        .map((substitution) => substitution.use))],
    }]));
}

/** Size the average character width is measured at: large enough that
 * integer-rounded advances of a hinting backend stay below 0.1% of the em. */
const AVERAGE_WIDTH_PROBE_PT = 1000;

/** Office line class by normalized authored family, for the families whose
 * document data (§17.8.3.20 `w:sig@csb0` code pages, else §17.8.3.2
 * `w:charset`) records one (core far-east-class.ts). A family with neither is
 * absent, and its installed face decides (WORD_UNRECORDED_FACE_LINE_CLASS).
 * So does the ANSI charset beside a signature without any code page: that is
 * what a producer writes for a font it does not have, also one that draws
 * kana, and it states nothing about the face. */
export function documentFamilyLineClasses(source: LayoutSourceStore): Map<string, boolean> {
  const codePages = source.fonts.familyCodePages ?? {};
  const charsets = source.fontFamilyCharsets;
  const classes = new Map<string, boolean>();
  for (const name of new Set([...Object.keys(codePages), ...Object.keys(charsets)])) {
    const pages = ownValue(codePages, name);
    const charsetHex = ownValue(charsets, name);
    const charset = charsetHex === undefined ? undefined : Number.parseInt(charsetHex, 16);
    const farEast = farEastClassFromCodePages(pages)
      ?? (charset === 0 && pages !== undefined && Number.parseInt(pages, 16) === 0
        ? undefined : farEastClassFromCharset(charset));
    const key = name.trim().toLowerCase();
    if (farEast !== undefined) classes.set(key, farEast || classes.get(key) === true);
  }
  return classes;
}

/** Normalized authored families the document records as Far East. Native
 * routes look up the record of the measured family (font-service.ts). */
export function documentFarEastFamilies(source: LayoutSourceStore): string[] {
  return [...documentFamilyLineClasses(source)].filter(([, farEast]) => farEast).map(([name]) => name).sort();
}

/** Every family layout can route for this document (authored, classified,
 * pitched and theme families). */
export function documentRoutedFontFamilies(source: LayoutSourceStore): string[] {
  return [...new Set([
    ...Object.keys(source.fonts.familyClasses),
    ...Object.keys(source.fonts.familyPitches),
    ...source.fonts.renderedFamilies,
    ...(source.fonts.majorFamily ? [source.fonts.majorFamily] : []),
    ...(source.fonts.minorFamily ? [source.fonts.minorFamily] : []),
  ])];
}

/** The routed families and their §17.8.3.1 alternate names: every name an
 * application face can serve this document under. An alternate's application
 * face is snapshotted and measured like a routed family's, so the first
 * alternate with a face is the one found, whenever its face loaded. */
export function documentFontFaceFamilies(source: LayoutSourceStore): string[] {
  const routed = documentRoutedFontFamilies(source);
  const altNames = source.fonts.familyAltNames;
  if (!altNames) return routed;
  return [...new Set([...routed, ...routed.flatMap((family) => fontFamilyAlternates(altNames, family))])];
}

/** The production text service alone: font inventory, resolver and Canvas
 * measurer. Native route enumeration resolves through this same service, so
 * the routes it measures are exactly the routes layout requests. */
export function createProductionTextLayoutService(
  source: LayoutSourceStore,
  options: Omit<ProductionLayoutServiceOptions, 'verticalGlyphMeasurement'>,
): TextLayoutService {
  const fontFamilyCharsets = Object.freeze(Object.fromEntries(
    Object.entries(source.fontFamilyCharsets)
      .map(([family, charset]) => [family.trim().toLowerCase(), charset]),
  ));
  const displayFaceFamily = (family: string): string => family
    .trim()
    .replace(/^(['"])(.*)\1$/, '$2');
  const normalizedFaceFamily = (family: string): string => displayFaceFamily(family)
    .toLowerCase();
  const loadedFaceStyle = (face: LoadedFontFaceRecord): 'normal' | 'italic' | null => {
    const style = face.style.trim().toLowerCase();
    return style === 'normal' || style === 'italic' ? style : null;
  };
  const loadedFaceWeights = (face: LoadedFontFaceRecord): number[] => {
    const weight = face.weight.trim().toLowerCase();
    if (weight === 'normal') return [400];
    if (weight === 'bold') return [700];
    if (/^\d+$/.test(weight)) {
      const numeric = Number(weight);
      return numeric >= 100 && numeric <= 900 ? [numeric] : [];
    }
    // WML exposes regular/bold tuples. A loaded CSS variable face may cover
    // both; use the same descriptor rule as the local-face preflight.
    return [400, 700].filter((tupleWeight) => fontFaceWeightCovers(weight, tupleWeight));
  };
  const loadedFaces = (faces: readonly LoadedFontFaceRecord[]) => faces.flatMap((face) => {
    if (face.status !== 'loaded') return [];
    const style = loadedFaceStyle(face);
    return style == null ? [] : loadedFaceWeights(face).map((weight) => ({
      family: normalizedFaceFamily(face.family),
      displayFamily: displayFaceFamily(face.family),
      weight,
      style,
    }));
  });
  const inventory: FontInventoryFace[] = (options.embeddedRoutes ?? []).map((route) => ({
      requestedFamily: route.requestedFamily,
      resolvedFamily: route.resolvedFamily,
      resourceIdentity: route.resourceIdentity,
      source: 'embedded' as const,
      weight: route.weight,
      style: route.style,
    }));
  // Caller resources are optional substitutes. An authored embedded face wins
  // the same tuple even when its loader supplies no numeric metric; do not
  // overwrite that face's measured/default metrics with caller alias geometry.
  const embeddedTuples = new Set(inventory.map((face) =>
    `${normalizedFaceFamily(face.requestedFamily)}:${face.weight}:${face.style}`));
  const unshadowed = (metrics: Readonly<Record<string, ResolvedFontMetric>> = {}) =>
    Object.fromEntries(Object.entries(metrics).filter(([key, metric]) =>
      !metric.sourceIdentity?.startsWith('provided-sfnt:')
      || !embeddedTuples.has(`${normalizedFaceFamily(metric.requestedFamily ?? key)}:${metric.weight ?? 400}:${metric.style ?? 'normal'}`)));
  const localMetrics = snapshotFontMetrics(unshadowed(options.localMetrics));
  const fontSet = options.fontSet === undefined ? activeFontSet() : options.fontSet;
  // Served faces are sized from their own tables (source-font-metrics.ts),
  // exactly as an installed or embedded face with the same tables.
  const sourceMetrics = options.sourceFonts || options.servedFaceLines
    ? sourceFontLineMetrics(options.sourceFonts, options.servedFaceLines,
      source.fonts.libreOfficeLineBoxes === true) : {};
  const appFaceIdentities = new Set(Object.values(sourceMetrics)
    .flatMap((metric) => metric.sourceIdentity?.startsWith('app-face:') ? [metric.sourceIdentity] : []));
  const fontMetrics = snapshotFontMetrics({
    ...sourceMetrics,
    ...localMetrics,
    ...unshadowed(options.fontMetrics),
  });
  for (const [requestedFamily, metric] of Object.entries(localMetrics)) {
    inventory.push({
      requestedFamily: metric.requestedFamily ?? requestedFamily,
      resolvedFamily: metric.family,
      source: 'local',
      ...(metric.sourceIdentity === undefined ? {} : { resourceIdentity: metric.sourceIdentity }),
      weight: metric.weight ?? 400,
      style: metric.style ?? 'normal',
    });
  }
  if (options.sourceFonts) {
    // A demanded family resolves to the faces its claiming source loaded: the
    // family's own faces, or those of the substitute that loaded for it
    // (LoadedFontSources.substitutions holds only substitutions with a loaded
    // face). Installed families were never demanded.
    const { names, loaded } = options.sourceFonts;
    // Presence of a served family is any face of it that loaded, whatever its
    // descriptors: an oblique (any angle range), a weight range, a stretch or
    // any other value is still matched by CSS for the family name, so it must
    // not be filtered by the exact-tuple projection used for application
    // faces (loadedFaces).
    const loadedSourceFamilies = new Map<string, string>();
    for (const face of loaded.faces) {
      const family = normalizedFaceFamily(face.family);
      if (family && !loadedSourceFamilies.has(family)) loadedSourceFamilies.set(family, displayFaceFamily(face.family));
    }
    const seen = new Set<string>();
    for (const name of names) {
      const key = fontFamilyKey(name);
      if (!key || seen.has(key)) continue;
      seen.add(key);
      const substitution = loaded.substitutions.get(key);
      const displayFamily = loadedSourceFamilies.get(normalizedFaceFamily(substitution?.family ?? name));
      if (displayFamily === undefined) continue;
      // CSS Fonts 4 §5.2 font matching: once any face of the served family is
      // loaded, the registered route paints every WordprocessingML tuple from
      // that family (nearest weight/style/stretch, synthesized bold/oblique
      // where the family lacks the face), exactly as CSS matching does for
      // the family name. WordprocessingML requests regular/bold ×
      // upright/italic, so each of those tuples resolves to the family.
      const tuples: { weight: number; style: 'normal' | 'italic' }[] = [];
      for (const weight of [400, 700]) {
        for (const style of ['normal', 'italic'] as const) tuples.push({ weight, style });
      }
      for (const { weight, style } of tuples) {
        inventory.push({
          requestedFamily: name,
          resolvedFamily: displayFamily,
          source: substitution ? 'substitute' : 'source',
          resourceIdentity: sourceFontResourceIdentity(displayFamily),
          ...(substitution?.script === undefined ? {} : { script: substitution.script }),
          weight,
          style,
        });
      }
    }
  }
  const context = options.measureContext;
  const routedFontFamilies = documentRoutedFontFamilies(source);
  // An application-owned @font-face with the authored family is a real Canvas
  // route, even though the library cannot read its font bytes. Snapshot loaded
  // tuples at service creation so line layout uses Canvas's own line box rather
  // than the pinned reference for a different version of the same family.
  // A face loaded after this snapshot needs a new layout service/pagination.
  const requestedNames = new Set(documentFontFaceFamilies(source).map(normalizedFaceFamily));
  // Any loaded application face declaring an authored family shadows the
  // system family for every tuple, whatever its descriptors (oblique, weight
  // 950...), even ones the exact-tuple inventory below cannot represent.
  const shadowedFamilies = new Set<string>();
  if (fontSet && typeof fontSet[Symbol.iterator] === 'function') {
    // Font sources register under private families (core
    // source-session.ts), so a face declaring an authored family is the
    // application's own, never a served face of this or another document.
    for (const face of fontSet) {
      if (!requestedNames.has(normalizedFaceFamily(face.family))) continue;
      if (face.status === 'loaded') shadowedFamilies.add(normalizedFaceFamily(face.family));
      for (const loaded of loadedFaces([face])) {
        const appIdentity = appFontResourceIdentity(loaded.displayFamily);
        inventory.push({
          requestedFamily: loaded.displayFamily,
          resolvedFamily: loaded.displayFamily,
          ...(appFaceIdentities.has(appIdentity) ? { resourceIdentity: appIdentity } : {}),
          source: 'css',
          weight: loaded.weight,
          style: loaded.style,
        });
      }
    }
  }
  // ECMA-376 §17.8.3.1: the `w:altName` names locate the same font when its
  // primary name is unavailable. For each routed family that is neither
  // installed nor application-shadowed, every regular/bold × upright/italic
  // tuple the authored name has no inventory face for takes the face of the
  // first alternate, in authored order, that has one for the tuple; the face
  // is registered under the authored name, so the route carries its metrics.
  // An installed alternate ends the search: the native family list of a
  // family with no face of its own names the alternates right after it
  // (font-routes.ts normalizeFontFamilyStack) and CSS matching selects it. Any inventory face
  // of the authored name keeps its tuple, a declared substitute included:
  // that is the caller's routing for the name, and alternates then act only
  // through the family list. The same holds for a name with a script-scoped
  // substitution, whether or not its substitute loaded. Each family's own alternates are tried against
  // the inventory as built above, never against a registration made here for
  // another family. Names are compared as the document wrote them.
  const scriptScopedFamilies = options.fontSubstitutes?.length
    ? docxScriptScopedFamilies(options.fontSubstitutes, options.installedSubstituteFamilies ?? [])
    : undefined;
  // The family lists name the alternates of a family only while that family
  // is not located (not installed, not application-shadowed, no inventory
  // face of its own): the alternates locate the font, they are not glyph
  // fallbacks of a font that was found.
  const openAltNames: Record<string, readonly string[]> = Object.create(null);
  if (source.fonts.familyAltNames) {
    const documentKey = (family: string): string => family.trim().toLowerCase();
    const tupleKey = (face: FontInventoryFace): string => `${face.weight ?? 400}:${face.style ?? 'normal'}`;
    const facesByFamily = new Map<string, FontInventoryFace[]>();
    for (const face of inventory) {
      const key = documentKey(face.requestedFamily);
      const faces = facesByFamily.get(key);
      if (faces) faces.push(face); else facesByFamily.set(key, [face]);
    }
    const installedNames = new Set((options.installedFamilies ?? []).map(documentKey));
    const routed = new Set<string>();
    for (const primary of routedFontFamilies) {
      const primaryKey = documentKey(primary);
      if (routed.has(primaryKey)) continue;
      routed.add(primaryKey);
      if (installedNames.has(primaryKey) || shadowedFamilies.has(primaryKey)) continue;
      // A script-scoped substitution for the authored name filters its
      // routes by script (font-service.ts withoutScopedSubstitutes); such a
      // name keeps the caller's routing and takes no registered alternate.
      if (scriptScopedFamilies && Object.hasOwn(scriptScopedFamilies, fontFamilyKey(primary))) continue;
      const alternates = fontFamilyAlternates(source.fonts.familyAltNames, primary);
      if (alternates.length === 0) continue;
      if (!facesByFamily.has(primaryKey) && !options.familiesLocated) openAltNames[primaryKey] = alternates;
      const covered = new Set((facesByFamily.get(primaryKey) ?? []).map(tupleKey));
      for (const alternate of alternates) {
        const key = documentKey(alternate);
        // A script-scoped substitute of the alternate stays with it: its
        // scope is keyed by the alternate's name.
        for (const face of facesByFamily.get(key) ?? []) {
          if (face.script !== undefined || covered.has(tupleKey(face))) continue;
          covered.add(tupleKey(face));
          inventory.push({ ...face, requestedFamily: primary });
        }
        if (installedNames.has(key) || shadowedFamilies.has(key)) break;
      }
    }
  }
  // An explicitly directed request uses the same metric implementation as
  // ordinary acquisition, but only a context exposing Canvas direction opts in.
  // Unknown structural/custom contexts retain their ordinary contract.
  const supportsDirectedContext = context !== null
    && ['ltr', 'rtl', 'inherit'].includes(context.direction ?? '')
    && ['start', 'end', 'left', 'right', 'center'].includes(context.textAlign ?? '');
  // Only a document that names a run language ever judges one; any other
  // keeps the untagged measurer identity and does no capability work.
  const namedFamilyOracle = context && source.carriesRunLanguage !== false
    ? options.namedFamilyOracle
      ?? createNamedFamilyOracle(options.symbolProbeOwner ?? context, options.symbolProbeCanvas)
    : undefined;
  const measure = (request: Readonly<GlyphMeasureRequest>) => {
    if (!context) return {
      advancePt: [...request.text].length * request.fontSizePt * 0.5,
      ascentPt: request.fontSizePt * 0.8,
      descentPt: request.fontSizePt * 0.2,
    };
    const previousFont = context.font;
    const savedFont = context.saveFont?.();
    const previousLetterSpacing = context.letterSpacing;
    const previousKerning = context.fontKerning;
    const previousDirection = request.baseDirection !== undefined ? context.direction : undefined;
    const previousTextAlign = request.baseDirection !== undefined ? context.textAlign : undefined;
    let previousLang: string | undefined;
    try {
      if (request.baseDirection !== undefined) {
        context.direction = request.baseDirection;
        // Native ink bounds must use the same physical left origin as retained
        // point geometry. Canvas start + RTL would instead use a right anchor.
        context.textAlign = 'left';
        if (context.direction !== request.baseDirection || context.textAlign !== 'left') {
          throw new TypeError('Canvas did not honor directed measurement and left anchor');
        }
      }
      context.font = canvasFontString(
        request.fontRoute,
        request.fontSizePt,
        request.weight,
        request.style,
      );
      // The route's language is part of what it measures (CanvasFontRoute.lang).
      // It is selected after the font: assigning the font settles the
      // reference-em plan (core reference-advances.ts) in the context's
      // ambient state, a per-font decision no run language changes.
      if (request.fontRoute.lang !== undefined) {
        previousLang = selectCanvasLanguage(context, request.fontRoute.lang);
      }
      context.letterSpacing = `${request.letterSpacingPt}px`;
      if (request.kerning != null) context.fontKerning = request.kerning ? 'normal' : 'none';
      const metrics = context.measureText(request.text);
      const horizontalInkBoundsAreTight =
        Number.isFinite(metrics.actualBoundingBoxLeft)
        && Number.isFinite(metrics.actualBoundingBoxRight);
      // Retain the historical full-advance fallback for consumers that need
      // a stable ink box (ruby, decoration, hit geometry), but label whether
      // the horizontal edges are genuinely tight. Whitespace-trimming
      // consumers must not infer sidebearings from the fallback box.
      const inkBounds = {
        xMinPt: horizontalInkBoundsAreTight
          ? -metrics.actualBoundingBoxLeft : 0,
        xMaxPt: horizontalInkBoundsAreTight
          ? metrics.actualBoundingBoxRight : metrics.width,
        ascentPt: metrics.actualBoundingBoxAscent,
        descentPt: metrics.actualBoundingBoxDescent,
      };
      return {
        advancePt: metrics.width,
        ...(request.baseDirection !== undefined ? { nativeBaseDirection: request.baseDirection } : {}),
        ascentPt: metrics.fontBoundingBoxAscent ?? metrics.actualBoundingBoxAscent ?? 0,
        descentPt: metrics.fontBoundingBoxDescent ?? metrics.actualBoundingBoxDescent ?? 0,
        ...(Object.values(inkBounds).every(Number.isFinite) ? {
          inkBounds,
          ...(horizontalInkBoundsAreTight ? { horizontalInkBoundsAreTight: true } : {}),
        } : {}),
      };
    } finally {
      if (request.baseDirection !== undefined) {
        context.direction = previousDirection;
        context.textAlign = previousTextAlign;
      }
      // The ambient language first, so a restore that plans (a plain `font`
      // assignment, on contexts without restoreFont) plans in it too.
      if (previousLang !== undefined) restoreCanvasLanguage(context, previousLang);
      if (savedFont !== undefined && context.restoreFont) context.restoreFont(savedFont);
      else context.font = previousFont;
      context.letterSpacing = previousLetterSpacing || '0px';
      if (request.kerning != null) context.fontKerning = previousKerning;
    }
  };
  return createTextLayoutService({
    ...(supportsDirectedContext ? {
      acquireProjectableNativeUnits: (requests, shape) => {
        // Each request remains one native word operation plus optional charged
        // ASCII suffix. Joined SPACE+Y probes are metrics, not new paint words.
        // Do not manufacture an isolated SPACE or split a contextual multiword
        // operation merely to make it look projectable.
        if (requests.some(request => !request.text.trimEnd()
          || request.text.replace(/ +$/u, '').includes(' '))) return undefined;
        const results = requests.map(request => shape({ ...request, measure: true, clusterGeometry: 'spaces' }));
        for (let index = 0; index < results.length; index++) {
          const request = requests[index]!, entry = results[index]!, result = entry.shape;
          if (result.spans.length !== 1) return undefined;
          if (request.baseDirection === 'rtl' && request.text.endsWith(' ')
            && !nativeVisiblePrefixMatches(request, result, entry.visiblePrefix)) return undefined;
          if (result.nativeBaseDirection !== request.baseDirection) throw new TypeError('Native unit receipt mismatch');
          if (!Number.isFinite(result.advancePt) || result.advancePt < 0
            || result.spans.map(span => span.text).join('') !== request.text) return undefined;
          let previous = 0;
          const boundaries = new Set([0, request.text.length, ...result.graphemeBoundaries]);
          for (const cluster of result.clusters ?? []) {
            if (request.text.slice(cluster.range.start, cluster.range.end) !== ' '
              || !boundaries.has(cluster.range.start) || !boundaries.has(cluster.range.end)
              || !Number.isFinite(cluster.offsetPt) || !Number.isFinite(cluster.advancePt)
              || cluster.offsetPt < previous || cluster.advancePt < 0
              || cluster.offsetPt + cluster.advancePt > result.advancePt) return undefined;
            previous = cluster.offsetPt + cluster.advancePt;
          }
          const spaces = request.text.split(' ').length - 1;
          if (spaces !== (result.clusters?.length ?? 0)) return undefined;
        }
        return results;
      },
    } : {}),
    ...(context ? {
      glyphContours: (request: Parameters<typeof acquireCanvasGlyphContours>[0]) =>
        acquireCanvasGlyphContours(request, options.textAdvancePlanner,
          options.symbolProbeCanvas as Parameters<typeof acquireCanvasGlyphContours>[2]),
      glyphContourFingerprint: 'canvas-half-coverage-contours-v3',
      ...(supportsDirectedContext ? { glyphContoursSupportDirection: true as const } : {}) } : {}),
    fonts: createFontResolver(inventory, {
      installedFamilies: options.installedFamilies,
      farEastFamilies: documentFarEastFamilies(source),
      alternateNames: openAltNames,
      shadowedFamilies: [...shadowedFamilies],
      regionalFamilyLists: Object.fromEntries((['sc', 'tc', 'hk', 'jp', 'kr'] as const).map(region => [
        region,
        Object.fromEntries([...new Set([...routedFontFamilies, 'sans-serif', 'serif', 'monospace'])]
          .map(family => [family, normalizeFontFamilyStack(
            family, source.fonts.familyClasses, source.fonts.familyPitches, region,
            source.fontFamilyCharsets, source.fonts.familyPanoses, openAltNames,
          )])),
      ])),
      scriptScopedFamilies,
      nativeRouteMetrics: options.nativeRouteMetrics,
      ...(options.sourceFonts ? { servedFamilies: options.sourceFonts.loaded.families } : {}),
      nativeFamilyLists: Object.fromEntries(routedFontFamilies.map((family) => [
        family,
        normalizeFontFamilyStack(
          family,
          source.fonts.familyClasses,
          source.fonts.familyPitches,
          undefined,
          source.fontFamilyCharsets,
          source.fonts.familyPanoses,
          openAltNames,
        ),
      ])),
    }),
    cjkFallback: options.cjkFallback,
    fontMetrics,
    ...(source.fonts.plainLineBoxes ? { plainLineBoxes: true } : {}),
    ...(source.fonts.libreOfficeLineBoxes ? { libreOfficeLineBoxes: true } : {}),
    ...(source.fonts.libreOfficeMsWordGridMetrics ? { libreOfficeMsWordGridMetrics: true } : {}),
    ...(source.fonts.noExternalLeading ? { noExternalLeading: true } : {}),
    eastAsiaFontCharsets: fontFamilyCharsets,
    ...(() => {
      // Symbol-encoded text (core symbol-font.ts) is judged by the core oracle
      // in this very measuring context, with the Canvas font each resolution
      // paints with (its complete family list, weight and style).
      const oracle = createSymbolFaceOracle(context, {
        probeOwner: options.symbolProbeOwner,
        ...(options.symbolProbeCanvas ? { createCanvas: options.symbolProbeCanvas } : {}),
      });
      const fontOf = (resolution: import('./font-service.js').FontResolution) =>
        canvasFontString(resolution.route, 32, resolution.weight, resolution.style);
      return {
        symbolText: (text: string, family: string, resolution: import('./font-service.js').FontResolution,
          convertedRoute: (converted: string) => import('./font-service.js').FontResolution,
          keepsShifted?: (shifted: string) => boolean) =>
          // The colour proof is for the route the converted text paints with.
          oracle.segments(text, family, fontOf(resolution), (converted) => fontOf(convertedRoute(converted)), keepsShifted),
        symbolDraws: (code: string, resolution: import('./font-service.js').FontResolution) =>
          oracle.draws(code, fontOf(resolution)),
        symbolMonochrome: (text: string, resolution: import('./font-service.js').FontResolution) =>
          oracle.monochrome(text, fontOf(resolution)),
      };
    })(),
    genericFamilies: Object.fromEntries(routedFontFamilies.map((family) => [
      family,
      classifyDocxFontGeneric(
        family, source.fonts.familyClasses, source.fonts.familyPitches, source.fonts.familyPanoses,
      ),
    ])),
    measurer: {
      // Vertical OpenType capability is consulted only by vertical acquisition.
      // DOM-dependent vertical documents cannot retain worker mode, so folding
      // that unused capability into the general text snapshot would make equal
      // horizontal main/worker services advertise unequal cache identities.
      // v4 owns temporary projectable
      // directed source bundles. Capability participates in the stable semantic
      // fingerprint, independently of source occurrence or cache history.
      // v6/v3: a shorthand the context grid-fits at its own size is measured
      // at the reference em (core reference-advances.ts).
      // +named-family-lang: run languages reach Canvas (named-family text, in
      // a font set that can prove it); untagged documents keep the identity.
      // v7/v4: no synthesized-face raster proofs; the painting face's
      // average character width is measured (averageCharWidthRatio).
      fingerprint: (supportsDirectedContext ? 'canvas-projectable-directed-prefix-text-metrics-v7'
        : context ? 'canvas-text-metrics-v4' : 'deterministic-text-metrics-v1')
        + (namedFamilyOracle?.available ? '+named-family-lang' : '')
        // +named-family-face: which named family draws a cluster is judged
        // (WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH's drawing face).
        + (namedFamilyOracle?.sentinelsApply ? '+named-family-face' : ''),
      ...(namedFamilyOracle ? {
        // Judged in the font set of the canvas that measures and paints (the
        // symbol oracle's owner); results live with this service's snapshot.
        namedFamiliesDraw: (request: Readonly<import('./text.js').NamedFamilyDrawRequest>) =>
          namedFamilyOracle!.draws(request.fontRoute.familyList, request.weight, request.style, request.text),
        namedFamilyDrawsCluster: (request: Readonly<import('./text.js').NamedFamilyDrawRequest>) =>
          namedFamilyOracle!.drawsCluster(request.fontRoute.familyList, request.weight, request.style, request.text),
      } : {}),
      measure,
      ...(context ? {
        // The OS/2 xAvgCharWidth definition over the face that paints the
        // route (core weightedAverageCharWidth), for every face alike.
        averageCharWidthRatio: (request: Readonly<import('./text.js').AverageCharWidthRequest>) =>
          weightedAverageCharWidth((character) => measure({
            text: character, fontRoute: request.fontRoute, fontSizePt: AVERAGE_WIDTH_PROBE_PT,
            weight: request.weight, style: request.style, letterSpacingPt: 0, kerning: false,
          }).advancePt, AVERAGE_WIDTH_PROBE_PT),
      } : {}),
      ...(supportsDirectedContext ? { measureDirected: measure } : {}),
    },
  });
}

export function createProductionLayoutServices(
  source: LayoutSourceStore,
  options: ProductionLayoutServiceOptions,
): LayoutServices {
  const text = createProductionTextLayoutService(source, options);
  const mathResources = options.mathResources ?? source.mathOccurrences.map(({ display, source: occurrenceSource }) => ({
    resourceKey: mathResourceKey(occurrenceSource, display ? 'display' : 'inline'),
    widthEm: 0,
    ascentEm: 0,
    descentEm: 0,
    available: false,
    diagnostics: [{
      code: 'UNSUPPORTED_FEATURE' as const,
      severity: 'warning' as const,
      message: 'The optional math renderer is unavailable; using the deterministic text fallback',
    }],
  }));
  const imageMetadata = source.imageMetadata;
  // The components below are engine-owned: the text service is built over this
  // module's own font resolver and canvas measurer, and copies what they
  // measure; the metadata services copy their records. Their results may be
  // sealed in place as processed plain data (acquisitionYieldsOwnedPlainData).
  const services: LayoutServices = Object.freeze({
    text: attestEngineOwnedServiceComponent(text),
    images: attestEngineOwnedServiceComponent(createImageMetadataService(imageMetadata)),
    math: attestEngineOwnedServiceComponent(createMathMetadataService(mathResources)),
    ...(options.allowFootnoteContinuation === true
      ? { allowFootnoteContinuation: true as const }
      : {}),
    verticalGlyphFingerprint: options.verticalGlyphMeasurement.fingerprint,
  });
  const occurrenceKeys = source.mathOccurrences.map(({ source: occurrenceSource, display }) =>
    mathResourceKey(occurrenceSource, display ? 'display' : 'inline'));
  const metadataKeys = mathResources.map((resource) => resource.resourceKey);
  const missingMetadata = occurrenceKeys.filter((key) => !metadataKeys.includes(key));
  const extraMetadata = metadataKeys.filter((key) => !occurrenceKeys.includes(key));
  if (missingMetadata.length || extraMetadata.length) {
    throw new Error(
      `Math metadata membership mismatch: missing [${missingMetadata.join(', ')}]; extra [${extraMetadata.join(', ')}]`,
    );
  }
  attachPrivateResourceLookup(
    services,
    options.mathDrawables ?? new Map(),
    mathResources.filter((resource) => resource.available !== false)
      .flatMap(mathDrawingKeys),
  );
  attachPaintResourceRegistry(
    services,
    source.paintResources,
  );
  // The document's charts are known now, before layout: start loading the
  // lazily loaded chart renderer so the first page that paints one does not
  // wait for it (core classic-chart-runtime).
  if (source.paintResources.descriptors.some((descriptor) => descriptor.kind === 'chart')) {
    preloadClassicChartRenderer();
  }
  attachVerticalGlyphMeasurementService(services, options.verticalGlyphMeasurement);
  return services;
}
