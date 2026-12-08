import type { CanvasFontRoute } from './canvas-route.js';
import type { ResolvedFontMetric } from './resource-metrics.js';
import { quoteCssFontFamily } from '../internal/css-font-family.js';
import { getGraphemeSegmenter } from '../text/sea-break.js';
import type { CanvasFontBoxProbeContext } from './canvas-font-box.js';
import { nativeRouteClusterEvidence, nativeRouteOwnershipFonts, nativeRouteSentinelsWork } from './native-route-line-metrics.js';

export interface LocalFontNormalLine {
  readonly ascentRatio: number;
  readonly descentRatio: number;
  readonly lineGapRatio: number;
}

/** One face × tuple of {@link measureFontFaceNormalLines}. */
export interface FontFaceNormalLineRequest {
  readonly face: FontFace;
  readonly weight: string | number;
  readonly style: string;
}

/** Measure the normal line of already-loaded faces × tuples (a variable
 * face measured at one instance, or a tuple the family synthesizes). Canvas
 * exposes its font box but omits leading; a CSS normal-line strut adds that
 * missing measurement, and U+200B creates a line without fallback glyph ink.
 * This is browser geometry, NOT access to OpenType hhea/OS/2 tables: it
 * cannot establish usWin, USE_TYPO_METRICS or code-page bits. Each family
 * must resolve to its face alone for the measurement to describe it. A
 * worker/foreign FontFaceSet has no matching DOM strut and yields null.
 *
 * The batch gives each request the result it would get alone: every strut of a linear-scale attempt is
 * appended in one host and read after one style/layout pass, so a batch
 * costs at most {@link LINEAR_PROBE_ATTEMPTS} layouts, never one (or two)
 * per request. Each request keeps its own attempt sequence: it halves its em
 * only while its own boxes do not scale linearly, and declines once a
 * measurement fails. The struts are independent blocks (`display: block`,
 * one U+200B each), so sharing a host changes no strut's height. */
export function measureFontFaceNormalLines(
  requests: readonly FontFaceNormalLineRequest[],
  fontSet: FontFaceSet,
  context: CanvasFontBoxProbeContext,
  emPx: number,
  ownerDocument: Document | null,
): (LocalFontNormalLine | null)[] {
  const results: (LocalFontNormalLine | null)[] = requests.map(() => null);
  if (!Number.isFinite(emPx) || emPx <= 0 || !ownerDocument?.body || ownerDocument.fonts !== fontSet) return results;
  // Engines may clamp a large requested size, so a successful measurement does
  // not prove the requested scale. Accept an em only when the box measured at
  // half that size scales linearly; otherwise halve and retry, and decline
  // (catalog fallback) when no measured scale is linear.
  let pending = requests.flatMap((request, index) => request.face.status === 'loaded' ? [{ index, request, em: emPx }] : []);
  for (let attempt = 0; attempt < LINEAR_PROBE_ATTEMPTS && pending.length > 0; attempt++) {
    const boxes = measureNormalBoxes(pending.flatMap(({ request, em }) => [
      { family: request.face.family, weight: request.weight, style: request.style, em },
      { family: request.face.family, weight: request.weight, style: request.style, em: em / 2 },
    ]), context, ownerDocument);
    const next: typeof pending = [];
    pending.forEach((item, position) => {
      const full = boxes[position * 2];
      const half = boxes[position * 2 + 1];
      if (!full || !half) return;
      if (scalesLinearly(full, half)) {
        results[item.index] = Object.freeze({
          ascentRatio: full.ascent / item.em,
          descentRatio: full.descent / item.em,
          lineGapRatio: (full.height - full.ascent - full.descent) / item.em,
        });
        return;
      }
      item.em /= 2;
      next.push(item);
    });
    pending = next;
  }
  return results;
}

/** Halvings tried before declining; bounds probe work per resource. */
const LINEAR_PROBE_ATTEMPTS = 4;

interface NormalBox { readonly height: number; readonly ascent: number; readonly descent: number }

interface NormalBoxRequest {
  readonly family: string;
  readonly weight: string | number;
  readonly style: string;
  readonly em: number;
}

/** The CSS normal line (strut height) and Canvas font box of each request,
 * from one host appended once: one style/layout pass for the whole list. */
function measureNormalBoxes(
  requests: readonly NormalBoxRequest[], context: CanvasFontBoxProbeContext, ownerDocument: Document,
): (NormalBox | null)[] {
  const results: (NormalBox | null)[] = requests.map(() => null);
  // The struts live in a closed shadow tree so application stylesheets
  // (including !important rules) cannot restyle them; each computed family
  // is checked as well, so the DOM height belongs to the face Canvas measures.
  const host = ownerDocument.createElement('div');
  host.style.cssText = 'all:initial;position:fixed;visibility:hidden;contain:strict;';
  if (typeof host.attachShadow !== 'function') return results;
  const previousFont = context.font;
  try {
    const root = host.attachShadow({ mode: 'closed' });
    const struts = requests.map(({ family, weight, style, em }) => {
      const font = `${style} ${weight} ${em}px ${quoteCssFontFamily(family)}`;
      const probe = ownerDocument.createElement('span');
      probe.style.cssText = `all:initial;display:block;white-space:pre;font:${font};line-height:normal;`;
      probe.textContent = '\u200b';
      root.append(probe);
      return { probe, font, family };
    });
    ownerDocument.body.append(host);
    const view = ownerDocument.defaultView;
    if (!view) return results;
    struts.forEach(({ probe, font, family }, index) => {
      try {
        if (unquoted(view.getComputedStyle(probe).fontFamily) !== unquoted(quoteCssFontFamily(family))) return;
        context.font = font;
        const box = context.measureText('');
        const height = probe.offsetHeight;
        const ascent = box.fontBoundingBoxAscent;
        const descent = box.fontBoundingBoxDescent;
        results[index] = Number.isFinite(height) && height > 0 && Number.isFinite(ascent)
          && ascent >= 0 && Number.isFinite(descent) && descent >= 0
          ? { height, ascent, descent } : null;
      } catch {
        // An unavailable measurement leaves the caller's catalog fallback intact.
      }
    });
    return results;
  } catch {
    return requests.map(() => null);
  } finally {
    host.remove();
    context.font = previousFont;
  }
}

/** Engines differ in whether a computed single family keeps its quotes. */
function unquoted(family: string): string {
  return family.trim().replace(/^(["'])(.*)\1$/, '$2');
}

/** offsetHeight is an integer CSS pixel, so each reading carries up to one
 * pixel of rounding; Canvas font boxes carry sub-pixel quantization. */
function scalesLinearly(full: NormalBox, half: NormalBox): boolean {
  return Math.abs(full.height - 2 * half.height) <= 3
    && Math.abs(full.ascent - 2 * half.ascent) <= 1
    && Math.abs(full.descent - 2 * half.descent) <= 1;
}

type ClusterEvidence = 'owned' | 'fallback' | 'unsettled';

interface CoverageRoute {
  /** Native evidence for one cluster; undefined when the realm cannot judge. */
  readonly measure: (cluster: string) => ClusterEvidence | undefined;
  /** Text results (bounded) and the per-cluster evidence they are built from. */
  readonly results: Map<string, boolean>;
  readonly clusters: Map<string, ClusterEvidence>;
}

const coverageRouteOf = (fonts: readonly [string, string]): CoverageRoute => ({
  measure: (cluster) => nativeRouteClusterEvidence(fonts, cluster),
  results: new Map(),
  clusters: new Map(),
});

/** The evidence for one cluster, measured once per prepared route. */
function clusterEvidence(prepared: CoverageRoute, cluster: string): ClusterEvidence | undefined {
  let evidence = prepared.clusters.get(cluster);
  if (evidence === undefined) {
    evidence = prepared.measure(cluster);
    if (evidence === undefined) return undefined;
    rememberCluster(prepared, cluster, evidence);
  }
  return evidence;
}

const PRINTABLE_ASCII = /^[\x20-\x7e]*$/;

/** Browser font fallback chooses a face per grapheme cluster, so ownership of
 * a text is ownership of each of its clusters. Printable ASCII clusters are
 * single characters. Without a segmenter the whole text is one unit. */
function clustersOf(text: string): Iterable<string> {
  if (PRINTABLE_ASCII.test(text)) return text;
  // Created on first non-ASCII text rather than at module evaluation: an ICU
  // break iterator costs several ms per realm and most texts never need one.
  const graphemes = getGraphemeSegmenter();
  if (!graphemes) return [text];
  return Array.from(graphemes.segment(text), (part) => part.segment);
}
const coverageResults = new WeakMap<ResolvedFontMetric, WeakMap<CanvasFontRoute, CoverageRoute>>();

/** Whether the face a measured metric describes draws every cluster of
 * `text`. No per-span DOM reads or font loads; bounded weak caches die with
 * the metric. Any fallback ink/advance revokes the measured vertical
 * projection, allowing the existing per-segment Canvas measurement to size
 * that span. A measured metric (`nativeRoutePrimaryFamily`) describes its
 * route's first available face; its clusters are judged with the route
 * sentinels (native-route-line-metrics.ts). */
export function localFontMetricCoversText(
  metric: ResolvedFontMetric, text: string, route: CanvasFontRoute | undefined,
): boolean {
  const nativeList = metric.nativeRoutePrimaryFamily;
  if (!nativeList || !text) return !metric.requiresGlyphCoverage || text.length === 0;
  if (!route) return false;
  const prepared = preparedCoverage(metric, nativeList, route);
  if (!prepared) return false;
  const cache = prepared.results;
  const cached = cache.get(text);
  if (cached !== undefined) return cached;
  // Native measurement happens once per distinct cluster, not per distinct
  // text, so a document costs about as many probes as it has distinct
  // clusters. Each cluster is measured on its own: a zero result for a whole
  // text does not prove every cluster is owned (a joiner can absorb an
  // unsupported combining mark).
  let covered = true;
  for (const cluster of clustersOf(text)) {
    const evidence = clusterEvidence(prepared, cluster);
    if (evidence === undefined) return false;
    if (evidence !== 'owned') { covered = false; break; }
  }
  if (cache.size >= 1024) cache.delete(cache.keys().next().value!);
  cache.set(text, covered);
  return covered;
}

/** The ownership probe of a measured metric on its route, created once per
 * metric and route; undefined when this realm's sentinels do not work. */
function preparedCoverage(
  metric: ResolvedFontMetric, nativeList: string, route: CanvasFontRoute,
): CoverageRoute | undefined {
  let byRoute = coverageResults.get(metric);
  if (!byRoute) { byRoute = new WeakMap(); coverageResults.set(metric, byRoute); }
  let prepared = byRoute.get(route);
  if (!prepared) {
    // The metric is attached to exactly this route (by its family list and
    // tuple); this realm's sentinels must work.
    if (!nativeRouteSentinelsWork()) return undefined;
    prepared = coverageRouteOf(nativeRouteOwnershipFonts(nativeList, metric.weight ?? 400, metric.style ?? 'normal'));
    byRoute.set(route, prepared);
  }
  return prepared;
}

/** Each grapheme cluster of `text` with whether the face a measured metric
 * describes draws it (see {@link localFontMetricCoversText}): true when it
 * draws every part of it, false when a later face demonstrably draws some
 * part of it, `undefined` when the proof settles neither (core
 * nativeRouteClusterEvidence). The whole result is undefined when the metric
 * is not a measured route line or this realm cannot judge. Same caches and
 * cost as the whole-text judgement. */
export function localFontMetricClusterOwnership(
  metric: ResolvedFontMetric, text: string, route: CanvasFontRoute | undefined,
): { readonly cluster: string; readonly owned: boolean | undefined }[] | undefined {
  const nativeList = metric.nativeRoutePrimaryFamily;
  if (!nativeList || !route) return undefined;
  const prepared = preparedCoverage(metric, nativeList, route);
  return prepared && clusterOwnership(prepared, text);
}

/** Per-family probes of {@link familyClusterOwnership}, owned by the caller
 * so that their results live no longer than the font snapshot they judged. */
export type FamilyOwnershipCache = Map<string, object>;

/** {@link localFontMetricClusterOwnership} for one family of a route's list
 * (its CSS text) that has no measured line: whether that family draws each
 * cluster, an absent family drawing none. Probes are retained in `cache`
 * per family and tuple (bounded); the caller scopes `cache` to one font
 * snapshot. */
export function familyClusterOwnership(
  familyText: string, weight: number, style: 'normal' | 'italic', text: string,
  cache: FamilyOwnershipCache,
): { readonly cluster: string; readonly owned: boolean | undefined }[] | undefined {
  const key = `${weight}\0${style}\0${familyText}`;
  let prepared = cache.get(key) as CoverageRoute | undefined;
  if (!prepared) {
    if (!nativeRouteSentinelsWork()) return undefined;
    prepared = coverageRouteOf(nativeRouteOwnershipFonts(familyText, weight, style));
    // Resource-governance bound, unrelated to layout or coverage decisions.
    if (cache.size >= 64) cache.delete(cache.keys().next().value!);
    cache.set(key, prepared);
  }
  return clusterOwnership(prepared, text);
}

function clusterOwnership(
  prepared: CoverageRoute, text: string,
): { cluster: string; owned: boolean | undefined }[] | undefined {
  const result: { cluster: string; owned: boolean | undefined }[] = [];
  for (const cluster of clustersOf(text)) {
    const evidence = clusterEvidence(prepared, cluster);
    if (evidence === undefined) return undefined;
    result.push({ cluster, owned: evidence === 'unsettled' ? undefined : evidence === 'owned' });
  }
  return result;
}

function rememberCluster(prepared: CoverageRoute, cluster: string, evidence: ClusterEvidence): void {
  // Resource-governance bound, unrelated to layout or coverage decisions.
  if (prepared.clusters.size >= 4096) prepared.clusters.delete(prepared.clusters.keys().next().value!);
  prepared.clusters.set(cluster, evidence);
}
