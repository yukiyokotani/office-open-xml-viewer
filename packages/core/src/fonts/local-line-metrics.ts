import type { CanvasFontRoute } from './canvas-route.js';
import type { ResolvedFontMetric } from './resource-metrics.js';
import { quoteCssFontFamily } from '../internal/css-font-family.js';
import { getGraphemeSegmenter } from '../text/sea-break.js';
import type { CanvasFontBoxProbeContext } from './canvas-font-box.js';
import { acceptNativeRouteClusters, nativeRouteClusterOwned, nativeRouteOwnershipFonts, nativeRouteSentinelsWork } from './native-route-line-metrics.js';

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
 * missing measurement. A lone <br> makes that line without any character: a
 * character outside the face's `unicode-range` (U+200B for `U+0-FF`) would
 * add the line of a fallback font.
 * This is browser geometry, NOT access to OpenType hhea/OS/2 tables: it
 * cannot establish usWin, USE_TYPO_METRICS or code-page bits. The line is
 * that of the family's first available font (CSS Fonts 4 §5): `face` must be
 * the family's only face, or its subset that holds U+0020. A worker/foreign
 * FontFaceSet has no matching DOM strut and yields null.
 *
 * The batch gives each request the result it would get alone: every strut of a linear-scale attempt is
 * appended in one host and read after one style/layout pass, so a batch
 * costs at most {@link LINEAR_PROBE_ATTEMPTS} layouts, never one (or two)
 * per request. Each request keeps its own attempt sequence: it halves its em
 * only while its own boxes do not scale linearly, and declines once a
 * measurement fails. The struts are independent blocks (`display: block`,
 * one <br> each), so sharing a host changes no strut's height. */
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
    const boxes = measureNormalBoxes(pending.flatMap(({ request, em }) => {
      // FontFace.family comes back quoted in some engines for some names.
      const family = unquoted(request.face.family);
      return [
        { family, weight: request.weight, style: request.style, em },
        { family, weight: request.weight, style: request.style, em: em / 2 },
      ];
    }), context, ownerDocument);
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
      probe.append(ownerDocument.createElement('br'));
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

/** How much of a text the face of a measured metric draws: `whole`, `part`
 * (some visible cluster, others fall back) or `none` of its visible clusters. */
export type MeasuredFaceShare = 'whole' | 'part' | 'none';

/** Blanks and default-ignorable characters (U+200B between Thai words). */
const INKLESS_RE = /^[\s\p{Default_Ignorable_Code_Point}]*$/u;

interface FaceCoverage {
  /** The font strings the judgement of a cluster compares. */
  readonly fonts: readonly [string, string];
  /** Text results (bounded) and the per-cluster answers they are built from. */
  readonly results: Map<string, MeasuredFaceShare>;
  readonly clusters: Map<string, boolean>;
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
const coverageResults = new WeakMap<ResolvedFontMetric, FaceCoverage>();

/** The share of `text` that the face a measured metric describes draws. No
 * per-span DOM reads or font loads; bounded weak caches die with the metric.
 * A measured metric (`nativeRoutePrimaryFamily`) describes its route's first
 * available face; its clusters are judged with the route sentinels
 * (native-route-line-metrics.ts). That proof names the face alone, so every
 * route of a metric shares its answers. Clusters without ink never make a
 * part: a text whose visible clusters all fall back is `none`. */
export function localFontMetricShare(
  metric: ResolvedFontMetric, text: string, route: CanvasFontRoute | undefined,
): MeasuredFaceShare {
  const nativeList = metric.nativeRoutePrimaryFamily;
  if (!nativeList || !text) return !metric.requiresGlyphCoverage || text.length === 0 ? 'whole' : 'none';
  if (!route) return 'none';
  let prepared = coverageResults.get(metric);
  if (!prepared) {
    // The metric is attached to its routes by family list and tuple; this
    // realm's sentinels must work.
    if (!nativeRouteSentinelsWork()) return 'none';
    const fonts = nativeRouteOwnershipFonts(nativeList, metric.weight ?? 400, metric.style ?? 'normal');
    prepared = {
      fonts,
      results: new Map(),
      clusters: new Map(),
    };
    coverageResults.set(metric, prepared);
  }
  const cache = prepared.results;
  const cached = cache.get(text);
  if (cached !== undefined) return cached;
  // Native measurement happens once per distinct cluster, not per distinct
  // text. Clusters that cannot join their neighbours are first tried
  // together; any other is measured on its own: a zero result for a whole
  // text does not prove every cluster is owned (a joiner can absorb an
  // unsupported combining mark).
  let draws = false;
  let lacks = false;
  let together = true;
  const { fonts, clusters } = prepared;
  for (const cluster of clustersOf(text)) {
    if (together && !clusters.has(cluster)) {
      together = acceptNativeRouteClusters(fonts, text, (plain) => clusters.has(plain),
        (plain) => rememberCluster(clusters, plain, true));
    }
    let owned = clusters.get(cluster);
    if (owned === undefined) {
      const measured = nativeRouteClusterOwned(fonts, cluster);
      if (measured === undefined) return 'none';
      owned = measured;
      rememberCluster(clusters, cluster, owned);
    }
    if (!owned) lacks = true;
    else if (!INKLESS_RE.test(cluster)) draws = true;
    if (draws && lacks) break;
  }
  const share: MeasuredFaceShare = !lacks ? 'whole' : draws ? 'part' : 'none';
  if (cache.size >= 1024) cache.delete(cache.keys().next().value!);
  cache.set(text, share);
  return share;
}

function rememberCluster(clusters: Map<string, boolean>, cluster: string, owned: boolean): void {
  // Resource-governance bound, unrelated to layout or coverage decisions.
  if (clusters.size >= 4096) clusters.delete(clusters.keys().next().value!);
  clusters.set(cluster, owned);
}
