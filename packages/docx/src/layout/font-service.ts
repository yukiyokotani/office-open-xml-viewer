import { cjkLangFromLanguage, type CjkLang, type ResolvedFontMetric } from '@silurus/ooxml-core';
import { fallbackFamilyList, type FallbackFamilyStack, type FallbackScript } from '@silurus/ooxml-core/internal/script-preload-accumulator';
import { parseFamilyList, quoteCssFontFamily, scopeServedFontFamilies } from '@silurus/ooxml-core/internal/css-font-family';
import type { LayoutDiagnostic } from './types.js';
import { stableFingerprint } from './fingerprint.js';
import { ownValue } from '@silurus/ooxml-core/internal/own-key';
import {
  createCanvasFontRoute,
  type CanvasFontRoute,
  type FontSubstituteScript,
} from '@silurus/ooxml-core';

export type FontResolutionSource = 'embedded' | 'local' | 'css' | 'source' | 'substitute' | 'native' | 'generic';
export type FontStyle = 'normal' | 'italic';

export interface FontRequest {
  readonly cjkFallback?: CjkLang;
  readonly language?: string;
  readonly requestedFamily?: string | null;
  readonly genericFamily?: 'serif' | 'sans-serif' | 'monospace';
  readonly weight?: number;
  readonly style?: FontStyle;
  /** Script that the requested text belongs to, when it belongs to one that a
   * scoped visual substitute covers. A scoped inventory face answers only such
   * a request; any other request resolves as if that face did not exist. */
  readonly script?: FontSubstituteScript;
  /** Fallback scripts (core fallbackScriptsOf) of the text this resolution
   * paints. Their library fallbacks move ahead of the generic family (core
   * fallbackFamilyList); Latin text keeps them after it. */
  readonly fallbackScripts?: readonly FallbackScript[];
}

export interface FontResolution {
  readonly requestedFamily: string;
  readonly resolvedFamily: string;
  readonly route: CanvasFontRoute;
  readonly source: FontResolutionSource;
  /** Identity of the registered resource that supplied this face, when known. */
  readonly resourceIdentity?: string;
  readonly weight: number;
  readonly style: FontStyle;
  readonly diagnostics: readonly LayoutDiagnostic[];
  readonly genericFamily: 'serif' | 'sans-serif' | 'monospace';
  /** Native resolution of a family the family presence probe found
   * installed: CSS font matching paints that installed family (synthesizing
   * weight/style), so the authored face is present on the host, not absent. */
  readonly installedFamily?: true;
  /** Native route: the measured normal line of the route's first available
   * face, installed authored face or fallback alike
   * (native-route-line-metrics.ts). Admitted only for clusters that face is
   * proven to draw. */
  readonly routeLineMetric?: NativeRouteLineMetric;
  /** The document's own record of the authored face (§17.8.3.20 code pages,
   * else §17.8.3.2 charset) puts it in Office's Far East class. The class is
   * the authored face's: it decides a measured line box whichever face
   * draws (line-breaker/font-metrics.ts measuredMetricForAuthoredClass). */
  readonly authoredFarEast?: true;
}

/** Plain, array-free projection of a measured native route line, so a
 * resolution stays structured-clone/deep-readonly plain data. */
export type NativeRouteLineMetric = Readonly<Pick<ResolvedFontMetric,
  'family' | 'requestedFamily' | 'weight' | 'style' | 'farEastCodePage' | 'requiresGlyphCoverage'
  | 'nativeRoutePrimaryFamily' | 'lineHeightRatio' | 'designAscentRatio' | 'designDescentRatio'
  | 'lineGapRatio' | 'normalAscentRatio' | 'normalDescentRatio' | 'normalLineGapRatio'>>;

/** The lists of a native route that start at each of its named families
 * after the first and before its generic keyword, in order: the rest of the
 * route each such family heads. Layout reads their measured lines to learn
 * which of those faces the host has (text.ts lineBoxFaces), so the
 * enumeration requests every one (native-route-line-metrics.ts). */
export function nativeRouteTailLists(familyList: string): { readonly family: string; readonly list: string }[] {
  const entries = parseFamilyList(familyList) ?? [];
  const generic = entries.findIndex((entry) => entry.generic);
  const end = generic < 0 ? entries.length : generic;
  const tails: { family: string; list: string }[] = [];
  for (let index = 1; index < end; index += 1) {
    tails.push({ family: entries[index]!.text, list: entries.slice(index).map((entry) => entry.text).join(', ') });
  }
  return tails;
}

export interface FontResolver {
  readonly fingerprint: string;
  resolve(request: Readonly<FontRequest>): FontResolution;
  /** The admitted measured line of a native family list (as
   * {@link FontResolution.routeLineMetric}), if any. */
  nativeRouteLineMetric?(familyList: string, weight: number, style: FontStyle): NativeRouteLineMetric | undefined;
  /** Whether the admitted table records the list's generic keyword as its
   * first available family ({@link nativeRouteGenericFirstKey}). */
  nativeRouteGenericFirst?(familyList: string, weight: number, style: FontStyle): boolean;
  /** Registry scope used only to delimit the shared run-context proof rule.
   * It does not authorize changing a scalar's slot or selected face. */
  configuredSubstituteScript?(requestedFamily: string | null | undefined): FontSubstituteScript | undefined;
  /** Script of the scoped substitute that actually wins this resource tuple.
   * Authored embedded/local/installed faces retain §17.3.2.26 scalar slots. */
  scopedSubstituteScript?(requestedFamily: string | null | undefined, weight?: number, style?: FontStyle): FontSubstituteScript | undefined;
}

export interface FontInventoryFace {
  readonly requestedFamily: string;
  readonly resolvedFamily: string;
  readonly source: Exclude<FontResolutionSource, 'generic' | 'native'>;
  readonly resourceIdentity?: string;
  readonly weight?: number;
  readonly style?: FontStyle;
  /** Visual substitute limited to one script (core `substitute-script.ts`). */
  readonly script?: FontSubstituteScript;
}

export interface FontResolverOptions {
  /** Immutable regional routes; their concrete outputs participate in cache identity. */
  readonly regionalFamilyLists?: Partial<Record<CjkLang, Readonly<Record<string, FamilyListSource>>>>;
  /** Stable DOCX fallback routes derived from document metadata and rendered
   * faces: a joined CSS list, or a stack whose script fallback groups the
   * resolver joins for the text each request paints (core fallbackFamilyList). */
  readonly nativeFamilyLists?: Readonly<Record<string, FamilyListSource>>;
  /**
   * Authored families (normalized) whose web substitute is script-scoped (core
   * substitute-script.ts), with the substitute families of that script. For a
   * request not in that script, those families are removed from EVERY route
   * of the family (explicit, native and regional CSS lists), so Canvas can
   * never select them for other characters, even as a CSS fallback.
   */
  /**
   * Normalized authored families proven installed on the host by the family
   * presence probe (any face of the family), independent of which styled
   * tuples the document requests. CSS font matching paints an installed family
   * for every tuple, synthesizing weight/style.
   */
  readonly installedFamilies?: readonly string[];
  /** Normalized authored families the document classes as Far East
   * ({@link FontResolution.authoredFarEast}). */
  readonly farEastFamilies?: readonly string[];
  /**
   * Normalized authored families declared by a loaded application FontFace,
   * in any descriptor. Such a face shadows the system family for every tuple,
   * so a system installation never describes what paints.
   */
  readonly shadowedFamilies?: readonly string[];
  readonly scriptScopedFamilies?: Readonly<Record<string, Readonly<{
    script: FontSubstituteScript;
    substituteFamilies: readonly string[];
  }>>>;
  /** Measured native route lines keyed by {@link nativeRouteMetricKey}. They
   * participate in cache identity: main and worker resolve the same table. */
  readonly nativeRouteMetrics?: Readonly<Record<string, NativeRouteLineMetric>>;
  /** Lower-cased served family → the private family this document's font
   * sources registered its faces under (core `LoadedFontSources.families`).
   * Every route list names it before the served family
   * (`scopeServedFontFamilies`), so this document's routes select its own
   * served faces and never another document's. */
  readonly servedFamilies?: ReadonlyMap<string, string>;
}

/** Exact native route identity: the complete CSS family list Canvas receives
 * and the normalized tuple. */
export function nativeRouteMetricKey(familyList: string, weight: number, style: FontStyle): string {
  return JSON.stringify([familyList, weight, style]);
}

/** The admitted-table key recording that a list's first available family is
 * its generic keyword (core NativeRouteGenericLine). It never equals a
 * {@link nativeRouteMetricKey}, so no resolution takes it for a line. */
export function nativeRouteGenericFirstKey(familyList: string, weight: number, style: FontStyle): string {
  return JSON.stringify(['generic', familyList, weight, style]);
}

// DOCX family keys use the locale-independent Unicode lowercase mapping. It is
// identical to toLocaleLowerCase('en-US') for every input (only lt/tr/az tailor
// lowercasing), but avoids per-call locale resolution on this per-segment path.
function normalizeFamily(value: string): string {
  return value.trim().toLowerCase();
}

function normalizedWeight(value: number | undefined): number {
  if (value == null || !Number.isFinite(value)) return 400;
  return Math.min(900, Math.max(100, Math.round(value / 100) * 100));
}

function freezeResolution(value: FontResolution): FontResolution {
  return Object.freeze({ ...value, diagnostics: Object.freeze([...value.diagnostics]) });
}

/** A route's family list: joined, or a stack joined per request. */
export type FamilyListSource = string | FallbackFamilyStack;

const familyListPresent = (list: FamilyListSource): boolean =>
  typeof list === 'string' ? list.trim() !== '' : list.lead.length > 0 || list.generic.trim() !== '' || list.after.length > 0;

function cssFamilyList(family: string, generic: FontResolution['genericFamily']): string {
  return `${quoteCssFontFamily(family)}, ${generic}`;
}

/**
 * Snapshot the font inventory used by one document. ECMA-376 §17.8.2 leaves
 * the substitution algorithm implementation-defined, so a substituted or
 * generic result is carried as an explicit diagnostic instead of being hidden
 * in paragraph geometry.
 */
export function createFontResolver(
  inventory: readonly FontInventoryFace[],
  options: Readonly<FontResolverOptions> = {},
): FontResolver {
  const sourcePriority: Readonly<Record<FontInventoryFace['source'], number>> = {
    embedded: 0,
    local: 1,
    css: 2,
    source: 3,
    substitute: 4,
  };
  const faces = inventory
    .filter((face) => face.requestedFamily.trim() && face.resolvedFamily.trim())
    .map((face) => Object.freeze({
      ...face,
      weight: normalizedWeight(face.weight),
      style: face.style ?? 'normal',
    }))
    .sort((a, b) => {
      const family = normalizeFamily(a.requestedFamily).localeCompare(normalizeFamily(b.requestedFamily));
      return family || sourcePriority[a.source] - sourcePriority[b.source]
        || a.resolvedFamily.localeCompare(b.resolvedFamily)
        || a.weight - b.weight
        || a.style.localeCompare(b.style);
    });
  const byFamily = new Map<string, (typeof faces)[number][]>();
  for (const face of faces) {
    const key = normalizeFamily(face.requestedFamily);
    byFamily.set(key, [...(byFamily.get(key) ?? []), face]);
  }
  const nativeFamilyLists = Object.freeze(Object.fromEntries(
    Object.entries(options.nativeFamilyLists ?? {})
      .filter(([family, familyList]) => family.trim() && familyListPresent(familyList))
      .map(([family, familyList]) => [normalizeFamily(family), familyList] as const)
      .sort(([a], [b]) => a.localeCompare(b)),
  ));
  const regionalFamilyLists = Object.freeze(Object.fromEntries(
    Object.entries(options.regionalFamilyLists ?? {}).map(([region, lists]) => [
      region,
      Object.freeze(Object.fromEntries(Object.entries(lists)
        .map(([family, list]) => [normalizeFamily(family), list] as const)
        .sort(([a], [b]) => a.localeCompare(b)))),
    ]).sort(([a], [b]) => String(a).localeCompare(String(b))),
  )) as Readonly<Partial<Record<CjkLang, Readonly<Record<string, FamilyListSource>>>>>;
  const familyListFor = (
    family: string,
    language: string | undefined,
    fallback: CjkLang | undefined,
  ): FamilyListSource | undefined => {
    const region = cjkLangFromLanguage(language) ?? fallback;
    // Both maps are keyed by authored face names: read own entries only.
    const regional = region ? regionalFamilyLists[region] : undefined;
    return (regional ? ownValue(regional, normalizeFamily(family)) : undefined)
      ?? ownValue(nativeFamilyLists, normalizeFamily(family));
  };
  // The route list for the text a request paints (FontRequest.fallbackScripts),
  // with `prefix` (a resolved face) ahead of every family of the list.
  const forText = (familyList: FamilyListSource, request: Readonly<FontRequest>, prefix?: string): string => {
    if (typeof familyList === 'string') return prefix ? `${quoteCssFontFamily(prefix)}, ${familyList}` : familyList;
    const stack = prefix ? { ...familyList, lead: [prefix, ...familyList.lead] } : familyList;
    return fallbackFamilyList(stack, request.fallbackScripts ?? []);
  };
  const scriptScopedFamilies = Object.freeze(Object.fromEntries(
    Object.entries(options.scriptScopedFamilies ?? {})
      .map(([family, scope]) => [normalizeFamily(family), Object.freeze({
        script: scope.script,
        substituteFamilies: Object.freeze([...scope.substituteFamilies]
          .map((name) => normalizeFamily(name)).sort()),
      })] as const)
      .sort(([a], [b]) => a.localeCompare(b)),
  ));
  // Remove a scoped substitute's families from a CSS family list. Names never
  // contain commas in these generated lists; each entry is a quoted family or
  // a CSS generic keyword.
  const withoutScopedSubstitutes = (
    familyList: string,
    requestedFamily: string,
    script: FontSubstituteScript | undefined,
  ): string => {
    const scope = ownValue(scriptScopedFamilies, normalizeFamily(requestedFamily));
    if (!scope || scope.script === script) return familyList;
    return familyList.split(',').map((entry) => entry.trim())
      .filter((entry) => !scope.substituteFamilies.includes(
        normalizeFamily(entry.replace(/^"(.*)"$/u, '$1').replaceAll('\\"', '"').replaceAll('\\\\', '\\')),
      ))
      .join(', ');
  };
  const installedFamilies = [...new Set((options.installedFamilies ?? []).map(normalizeFamily))].sort();
  const installedFamilySet = new Set(installedFamilies);
  const farEastFamilies = [...new Set((options.farEastFamilies ?? []).map(normalizeFamily))].sort();
  const farEastFamilySet = new Set(farEastFamilies);
  const shadowedFamilies = [...new Set((options.shadowedFamilies ?? []).map(normalizeFamily))].sort();
  const shadowedFamilySet = new Set(shadowedFamilies);
  const nativeRouteMetrics = Object.freeze(Object.fromEntries(
    Object.entries(options.nativeRouteMetrics ?? {}).sort(([a], [b]) => a.localeCompare(b)),
  ));
  const servedFamilies = options.servedFamilies?.size ? options.servedFamilies : undefined;
  const fingerprint = stableFingerprint('fonts', {
    faces, nativeFamilyLists, regionalFamilyLists, scriptScopedFamilies,
    ...(installedFamilies.length > 0 ? { installedFamilies } : {}),
    ...(farEastFamilies.length > 0 ? { farEastFamilies } : {}),
    ...(shadowedFamilies.length > 0 ? { shadowedFamilies } : {}),
    ...(Object.keys(nativeRouteMetrics).length > 0 ? { nativeRouteMetrics } : {}),
    ...(servedFamilies ? { servedFamilies: [...servedFamilies].sort(([a], [b]) => a.localeCompare(b)) } : {}),
  });
  const served = (familyList: string): string => scopeServedFontFamilies(familyList, servedFamilies);
  const servedAliases = new Set(servedFamilies?.values());
  // A native route line is measured on the unscoped list (native route
  // enumeration runs before any font loads). It still describes the scoped
  // route when its first available family precedes every served family:
  // the scoped list agrees with the measured one up to that family. A served
  // face at or before it is a registered face, which native measurement
  // declines (core native-route-line-metrics.ts).
  const nativeMetricFor = (familyList: string, scoped: string, weight: number, style: FontStyle) => {
    const metric = ownValue(nativeRouteMetrics, nativeRouteMetricKey(familyList, weight, style));
    if (!metric || scoped === familyList) return metric;
    const entries = parseFamilyList(scoped) ?? [];
    const primary = entries.findIndex((entry) => entry.text === metric.nativeRoutePrimaryFamily);
    const servedAt = entries.findIndex((entry) => !entry.generic && servedAliases.has(entry.name));
    return primary >= 0 && (servedAt < 0 || primary < servedAt) ? metric : undefined;
  };

  // Every shaped script span, line segment and east-Asian line floor asks for a
  // resolution, and each fresh answer carried its own copy of the complete CSS
  // family list plus a percent-encoded route fingerprint (together ~1.7 KB for
  // a registered local face). A long document retained hundreds of thousands
  // of value-identical copies across the text caches and the retained layout.
  // `resolve` is a pure function of the request fields below and this
  // resolver's immutable snapshot, and every resolution is deep-frozen, so
  // equal requests share one answer. The raw fields are the key (not their
  // normalized forms), so each entry is exactly what that request computed.
  // The bound only caps pathological documents; a miss recomputes.
  const resolutionMemoLimit = 4096;
  const resolutions = new Map<string, FontResolution>();
  // One resource selector serves resolution and the scope gate. Inventory
  // priority, exact tuple matching and script admission cannot diverge.
  const selectedFace = (family: string, weight: number, style: FontStyle, script?: FontSubstituteScript) =>
    (byFamily.get(normalizeFamily(family)) ?? []).find((candidate) =>
      candidate.weight === weight && candidate.style === style
      && (candidate.script === undefined || candidate.script === script));
  const resolveUncached = (request: Readonly<FontRequest>): FontResolution => {
    const requestedFamily = request.requestedFamily?.trim() || request.genericFamily || 'sans-serif';
    const weight = normalizedWeight(request.weight);
    const style = request.style ?? 'normal';
    const face = selectedFace(requestedFamily, weight, style, request.script);
    if (face) {
      const diagnostics: LayoutDiagnostic[] = face.source === 'substitute'
        ? [{
            code: 'UNSUPPORTED_FEATURE',
            severity: 'warning',
            message: `ECMA-376 §17.8.2 implementation-dependent font substitution: ${requestedFamily} resolved to ${face.resolvedFamily}`,
          }]
        : [];
      const fallbackList = familyListFor(requestedFamily, request.language, request.cjkFallback);
      const familyList = fallbackList
        ? forText(fallbackList, request, face.resolvedFamily)
        : cssFamilyList(face.resolvedFamily, request.genericFamily ?? 'sans-serif');
      return freezeResolution({
        requestedFamily,
        resolvedFamily: face.resolvedFamily,
        route: createCanvasFontRoute(
          served(withoutScopedSubstitutes(familyList, requestedFamily, request.script)),
          'registered',
        ),
        source: face.source,
        ...(face.resourceIdentity === undefined ? {} : { resourceIdentity: face.resourceIdentity }),
        ...(farEastFamilySet.has(normalizeFamily(requestedFamily)) ? { authoredFarEast: true as const } : {}),
        weight,
        style,
        diagnostics,
        genericFamily: request.genericFamily ?? 'sans-serif',
      });
    }

    const generic = request.genericFamily ?? 'sans-serif';
    const authored = request.requestedFamily?.trim();
    if (authored) {
      const familyList = forText(familyListFor(authored, request.language, request.cjkFallback)
        ?? cssFamilyList(authored, generic), request);
      // Only a system installation (the family presence probe) shows that CSS
      // matching paints this family; an application resource under a private
      // alias does not. An application @font-face declaring the authored
      // family shadows the system family for every tuple, so the system face
      // cannot describe it.
      const candidates = byFamily.get(normalizeFamily(authored)) ?? [];
      const installedFamily = !shadowedFamilySet.has(normalizeFamily(authored))
        && !candidates.some((candidate) => candidate.source === 'css')
        && installedFamilySet.has(normalizeFamily(authored));
      const nativeList = withoutScopedSubstitutes(familyList, authored, request.script);
      const route = createCanvasFontRoute(served(nativeList), 'native');
      // The route's first available face paints (the installed authored face
      // itself, or a fallback); its measured normal line, when one was
      // admitted for this exact list, describes it.
      const routeLineMetric = nativeMetricFor(nativeList.trim(), route.familyList, weight, style);
      return freezeResolution({
        ...(installedFamily ? { installedFamily: true as const } : {}),
        ...(routeLineMetric ? { routeLineMetric } : {}),
        ...(farEastFamilySet.has(normalizeFamily(authored)) ? { authoredFarEast: true as const } : {}),
        requestedFamily,
        resolvedFamily: authored,
        route,
        source: 'native',
        weight,
        style,
        diagnostics: [],
        genericFamily: generic,
      });
    }
    return freezeResolution({
      requestedFamily,
      resolvedFamily: generic,
      route: createCanvasFontRoute(
        served(forText(familyListFor(generic, request.language, request.cjkFallback) ?? generic, request)),
        'generic',
      ),
      source: 'generic',
      weight,
      style,
      diagnostics: [],
      genericFamily: generic,
    });
  };

  return Object.freeze({
    fingerprint,
    configuredSubstituteScript(requestedFamily: string | null | undefined): FontSubstituteScript | undefined {
      return requestedFamily ? ownValue(scriptScopedFamilies, normalizeFamily(requestedFamily))?.script : undefined;
    },
    scopedSubstituteScript(requestedFamily: string | null | undefined, weight?: number, style?: FontStyle): FontSubstituteScript | undefined {
      const family = requestedFamily?.trim();
      if (!family) return undefined;
      const script = ownValue(scriptScopedFamilies, normalizeFamily(family))?.script;
      if (!script) return undefined;
      // Same priority and tuple selection as resolveUncached: a configured
      // substitute is insufficient when an authored resource outranks it.
      const face = selectedFace(family, normalizedWeight(weight), style ?? 'normal', script);
      return face?.source === 'substitute' && face.script === script ? script : undefined;
    },
    nativeRouteLineMetric(familyList: string, weight: number, style: FontStyle): NativeRouteLineMetric | undefined {
      return ownValue(nativeRouteMetrics, nativeRouteMetricKey(familyList, normalizedWeight(weight), style));
    },
    nativeRouteGenericFirst(familyList: string, weight: number, style: FontStyle): boolean {
      return ownValue(nativeRouteMetrics, nativeRouteGenericFirstKey(familyList, normalizedWeight(weight), style))
        !== undefined;
    },
    resolve(request: Readonly<FontRequest>): FontResolution {
      const key = JSON.stringify([
        request.requestedFamily ?? null,
        request.genericFamily ?? null,
        request.weight ?? null,
        request.style ?? null,
        request.language ?? null,
        request.cjkFallback ?? null,
        request.script ?? null,
        request.fallbackScripts?.join(',') ?? '',
      ]);
      const retained = resolutions.get(key);
      if (retained) return retained;
      const resolution = resolveUncached(request);
      resolutions.set(key, resolution);
      if (resolutions.size > resolutionMemoLimit) {
        resolutions.delete(resolutions.keys().next().value as string);
      }
      return resolution;
    },
  });
}
