import {
  canvasFontRouteFaces,
  canvasFontRouteWithLanguage,
  createCanvasFontRoute,
  graphemeClusterOffsets,
  type CanvasFontRoute,
} from '@silurus/ooxml-core';
import { parseFamilyList } from '@silurus/ooxml-core/internal/css-font-family';
import {
  WORD_BALANCED_RUN_SPACING_KANA_PROBE,
  wordBalancedRunSpacingClass,
  wordBalancedRunSpacingEmWide,
} from '../layout/line-compatibility.js';
import type { FontStyle } from '../layout/font-service.js';
import type { TextLayoutService } from '../layout/text.js';
import { segmentLanguageParts } from './language-parts.js';
import type { LayoutSeg, LayoutTextSeg, LineLayoutEnvironment } from './model.js';

/**
 * Whether WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH applies to the lines being
 * laid out: lines that run in the physical horizontal direction
 * (LineLayoutEnvironment.horizontalLineFlow, the flow of the story actually
 * entered) and the lines of a rotated table cell. It was measured in such
 * lines only; its doubled spacing and its automatic gap apply there alone.
 */
export function balancedRunSpacingFlows(
  environment: Pick<LineLayoutEnvironment, 'horizontalLineFlow' | 'rotatedCellFlow'>,
): boolean {
  return environment.horizontalLineFlow === true || environment.rotatedCellFlow === true;
}

type EmGlyphJudge = (fontRoute: CanvasFontRoute, weight: number, style: FontStyle, grapheme: string) => boolean | undefined;

/** The named families of a route, before its first generic, each as a route
 * of its own: the faces a cluster may be drawn by in list order (CSS Fonts 4
 * §5). Null for an unparsable list. */
function namedFamilyRoutes(route: CanvasFontRoute): readonly CanvasFontRoute[] | null {
  const entries = parseFamilyList(route.familyList);
  if (!entries) return null;
  const firstGeneric = entries.findIndex((entry) => entry.generic);
  return (firstGeneric < 0 ? entries : entries.slice(0, firstGeneric))
    .map((entry) => createCanvasFontRoute(entry.text, route.scope));
}

/** Per family list and tuple: its named families, the index of the family
 * that draws each judged grapheme, and per family index whether that family
 * draws every kana while none before it draws any. Host coverage does not
 * change for a service's life (its coverage oracle remembers its own
 * judgements too), so it is kept per service across paragraphs; each table
 * is bounded and starts afresh when full. */
interface FamilyCoverage {
  readonly routes: readonly CanvasFontRoute[] | null;
  readonly glyphFace: Map<string, number>;
  readonly kanaFace: Map<number, boolean>;
}
const COVERAGE_LISTS_PER_SERVICE = 256;
const COVERAGE_GRAPHEMES_PER_LIST = 4096;
const coverageByService = new WeakMap<object, Map<string, FamilyCoverage>>();
const JUDGED_FACES = 256;
const JUDGED_GRAPHEMES = 4096;
const JUDGED_SIZES_PER_SERVICE = 64;
const judgesByService = new WeakMap<object, Map<number, EmGlyphJudge>>();
const KANA_PROBE = [...WORD_BALANCED_RUN_SPACING_KANA_PROBE];
const KANA_PROBED = new Set(KANA_PROBE);

/** Judges em-glyph characters by the face that draws them. The rule's
 * criterion is one face: its kana and the judged glyph. That face is
 * identified from the host's font coverage (the service's
 * namedFamilyDrawsCluster, the route sentinels), for every font alike: the
 * glyph's face is the first named family of the route that draws it, and
 * that face must draw every kana while no family before it draws any, so the
 * route draws every kana from it as well. Where coverage cannot be judged,
 * or a kana or the glyph falls to a generic or fallback face, no face is
 * established and the glyph keeps single spacing (as in a document that
 * names no run language, whose text service has no coverage oracle:
 * production-services.ts). The judgement is undefined, not false, where no
 * named family draws the glyph or none can be asked: the grid delta then
 * stays as the segment has it.
 *
 * Advances are then measured through the route (the face it draws them
 * with), as glyph advances without spacing or kerning. The kana of the face
 * must be one em wide, and one face must draw them all: each is judged once
 * for all kana together, as one string. Judgements are host facts for the service's
 * life: one judge per service and size (judgesByService) remembers each
 * face's kana verdict and each face and grapheme's verdict across
 * paragraphs, in bounded tables that start afresh when full. */
function emGlyphJudge(
  service: Pick<TextLayoutService, 'routeAdvancePt' | 'namedFamilyDrawsCluster'>,
  fontSizePt: number,
): EmGlyphJudge {
  const routeAdvancePt = service.routeAdvancePt?.bind(service);
  const drawsCluster = service.namedFamilyDrawsCluster?.bind(service);
  if (!routeAdvancePt || !drawsCluster) return () => undefined;
  const faces = new Map<string, boolean>();
  const glyphs = new Map<string, boolean | undefined>();
  let families = coverageByService.get(service);
  if (!families) coverageByService.set(service, families = new Map());
  let lastRoute: CanvasFontRoute | undefined;
  let lastWeight = 0;
  let lastStyle: FontStyle | undefined;
  let face = '';
  let familyKey = '';
  return (fontRoute, weight, style, grapheme) => {
    if (fontRoute !== lastRoute || weight !== lastWeight || style !== lastStyle) {
      lastRoute = fontRoute;
      lastWeight = weight;
      lastStyle = style;
      face = JSON.stringify([fontRoute.fingerprint, fontRoute.lang ?? null, weight, style]);
      familyKey = JSON.stringify([fontRoute.familyList, weight, style]);
    }
    const key = `${face}${grapheme}`;
    const known = glyphs.get(key);
    if (known !== undefined || glyphs.has(key)) return known;
    const advancePt = (text: string) => routeAdvancePt({ text, fontRoute, fontSizePt, weight, style });
    let kanaEmWide = faces.get(face);
    if (kanaEmWide === undefined) {
      if (faces.size >= JUDGED_FACES) faces.clear();
      // One measurement of all kana: one em each on average.
      kanaEmWide = wordBalancedRunSpacingEmWide(
        advancePt(WORD_BALANCED_RUN_SPACING_KANA_PROBE) / KANA_PROBE.length, fontSizePt);
      faces.set(face, kanaEmWide);
    }
    let double: boolean | undefined = kanaEmWide
      && (KANA_PROBED.has(grapheme) || wordBalancedRunSpacingEmWide(advancePt(grapheme), fontSizePt));
    if (double) {
      let named = families.get(familyKey);
      if (!named) {
        if (families.size >= COVERAGE_LISTS_PER_SERVICE) families.clear();
        families.set(familyKey, named = { routes: namedFamilyRoutes(fontRoute), glyphFace: new Map(), kanaFace: new Map() });
      }
      const draws = (route: CanvasFontRoute, cluster: string) =>
        drawsCluster({ text: cluster, fontRoute: route, weight, style });
      const { routes, glyphFace, kanaFace } = named;
      const drawsKana = (at: number): boolean => {
        let whole = kanaFace.get(at);
        if (whole === undefined) {
          const own = routes![at]!;
          // The families before it, as one list: none may draw a kana.
          const before = at === 0 ? undefined
            : createCanvasFontRoute(routes!.slice(0, at).map((route) => route.familyList).join(', '), own.scope);
          whole = draws(own, WORD_BALANCED_RUN_SPACING_KANA_PROBE)
            && (before === undefined || !KANA_PROBE.some((kana) => draws(before, kana)));
          kanaFace.set(at, whole);
        }
        return whole;
      };
      let index = glyphFace.get(grapheme);
      if (index === undefined) {
        index = !routes?.length ? -1
          : KANA_PROBED.has(grapheme) && drawsKana(0) ? 0
            : routes.findIndex((route) => draws(route, grapheme));
        if (glyphFace.size >= COVERAGE_GRAPHEMES_PER_LIST) glyphFace.clear();
        glyphFace.set(grapheme, index);
      }
      double = index < 0 ? undefined : drawsKana(index);
    }
    if (glyphs.size >= JUDGED_GRAPHEMES) glyphs.clear();
    glyphs.set(key, double);
    return double;
  };
}

/** Whether the grapheme cluster `[start, end)` of a segment is double width:
 * it takes its run spacing twice (WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH) and
 * the whole grid delta (WORD_BALANCED_LINES_AND_CHARS_GRID_DELTA). Undefined
 * for a character that was not measured or whose face is not established.
 * Shared by the spacing pass and the automatic gap, so both read one
 * judgement. */
export type BalancedRunSpacingDoubles = (segment: LayoutTextSeg, start: number, end: number) => boolean | undefined;

/** One walker per paragraph build; the judges it consults are kept per
 * service and size across paragraphs (judgesByService). */
export function balancedRunSpacingDoubles(): BalancedRunSpacingDoubles {
  let lastSegment: LayoutTextSeg | undefined;
  let parts: ReturnType<typeof segmentLanguageParts>;
  let partIndex = 0;
  const routes = new Map<string | undefined, CanvasFontRoute>();
  return (segment, start, end) => {
    if (segment.balancedRunSpacingPt === undefined || start >= end) return false;
    const kind = wordBalancedRunSpacingClass(segment.text.codePointAt(start)!);
    if (kind !== 'em-glyph') return kind && kind === 'double';
    const service = segment.textLayoutService;
    const route = segment.fontRoute;
    if (!service || !route) return undefined;
    const request = segment.textShapeRequest;
    const fontSizePt = request?.fontSizePt ?? segment.fontSize;
    let bySize = judgesByService.get(service);
    if (!bySize) judgesByService.set(service, bySize = new Map());
    let judge = bySize.get(fontSizePt);
    if (!judge) {
      if (bySize.size >= JUDGED_SIZES_PER_SERVICE) bySize.clear();
      bySize.set(fontSizePt, judge = emGlyphJudge(service, fontSizePt));
    }
    // The cluster is drawn through the segment's route in the language of
    // its stretch (language-parts.ts), as paint draws it. Clusters of one
    // segment are visited in order: walk its stretches with them.
    if (segment !== lastSegment) {
      lastSegment = segment;
      parts = segmentLanguageParts(segment);
      partIndex = 0;
      routes.clear();
    }
    let clusterRoute = route;
    if (parts) {
      if (start < parts[partIndex]!.start) partIndex = 0;
      while (partIndex + 1 < parts.length && parts[partIndex]!.end <= start) partIndex += 1;
      const lang = parts[partIndex]!.lang;
      if (lang !== route.lang) {
        clusterRoute = routes.get(lang)
          ?? routes.set(lang, canvasFontRouteWithLanguage(canvasFontRouteFaces(route), lang)).get(lang)!;
      }
    }
    return judge(
      clusterRoute,
      request?.weight ?? (segment.bold ? 700 : 400),
      request?.style ?? (segment.italic ? 'italic' : 'normal'),
      segment.text.slice(start, end),
    );
  };
}

/**
 * WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH: a double-width character takes the
 * run's §17.3.2.35 spacing twice. Each segment keeps its shape and its
 * uniform `charSpacing`; the second spacing of each double-width cluster is
 * a per-cluster advance adjustment ({@link LayoutTextSeg.punctuationCompressions},
 * `{ end, adjustmentPt }`), which measurement, line fitting, intrinsic
 * sizing, cluster geometry, justification and paint already honour. Like
 * `charSpacing` it is not scaled by §17.3.2.43 w:w.
 *
 * WORD_BALANCED_LINES_AND_CHARS_GRID_DELTA: a double-width character takes
 * the whole charSpace of the grid, a single-width one half. A segment is set
 * in one share throughout (`widthBalanceGridDeltaFactor`); each cluster of
 * the other class gets the difference as an adjustment of the same kind.
 *
 * Runs after WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND has turned the
 * settled compressions into capacities (deferPunctuationCompressions), so a
 * negative spacing is never taken for a compression the line may withdraw;
 * that rule's materialisation adds to these entries by `end`. Segment
 * widths are not settled yet (measuredWidth is set by line layout), so
 * nothing else needs updating here.
 */
export function retainBalancedRunSpacing(
  segs: readonly LayoutSeg[],
  doubles: BalancedRunSpacingDoubles,
  gridDeltaPt = 0,
): void {
  for (const seg of segs) {
    if (!('text' in seg)) continue;
    const spacingPt = seg.balancedRunSpacingPt;
    if (spacingPt === undefined || seg.text.length === 0) continue;
    // What a cluster of the segment's other class adds to the pitch.
    const factor = seg.widthBalanceGridDeltaFactor;
    const gridPt = factor === undefined || seg.script === 'ascii' || seg.snapToCharacterGrid === false
      ? 0 : (factor === 1 ? -gridDeltaPt : gridDeltaPt) / 2;
    if (spacingPt === 0 && gridPt === 0) continue;
    const bounds = graphemeClusterOffsets(seg.text);
    const adjustments: { end: number; adjustmentPt: number }[] = [];
    // A mark's on-demand capacity counts half its effective spacing
    // (punctuation-on-demand.ts capacityPx): a doubled mark's capacity
    // records its second spacing.
    const capacities = seg.punctuationCompressionCapacities;
    let capacityIndex = 0;
    let gridAdjusted = false;
    let markedCapacities: { end: number; adjustmentPt: number; balancedSpacingPt?: number }[] | undefined;
    for (let index = 0, start = 0; start < seg.text.length; index += 1) {
      const end = bounds[index] ?? seg.text.length;
      if (end <= start) continue;
      const double = doubles(seg, start, end);
      const other = gridPt !== 0 && double === (factor !== 1);
      let adjustmentPt = (double ? spacingPt : 0) + (other ? gridPt : 0);
      // U+FF9E and U+FF9F extend the cluster before them; each is a
      // single-width character of its own on the grid.
      if (gridPt !== 0 && factor === 1) {
        for (let at = start + 1; at < end; at += 1) if (/[\uff9e\uff9f]/u.test(seg.text[at]!)) adjustmentPt += gridPt;
      }
      gridAdjusted ||= other;
      if (adjustmentPt !== 0) adjustments.push({ end, adjustmentPt });
      if (double && spacingPt !== 0 && capacities) {
        while (capacityIndex < capacities.length && capacities[capacityIndex]!.end < end) capacityIndex += 1;
        if (capacities[capacityIndex]?.end === end) {
          markedCapacities ??= capacities.map((entry) => ({ ...entry }));
          markedCapacities[capacityIndex]!.balancedSpacingPt = spacingPt;
        }
      }
      start = end;
    }
    if (markedCapacities) seg.punctuationCompressionCapacities = Object.freeze(markedCapacities.map((entry) => Object.freeze(entry)));
    if (adjustments.length === 0) continue;
    seg.balancedRunSpacingAdjusted = true;
    // A double-width cluster of a segment set in half of it adds both.
    if (gridAdjusted) seg.balancedGridAdjustmentPt = factor === 1 ? gridPt : spacingPt + gridPt;
    // Merge into the ascending list, one entry per end (paint reads one
    // adjustment per cluster end).
    const merged: { end: number; adjustmentPt: number }[] = [];
    const existing = seg.punctuationCompressions ?? [];
    let i = 0;
    let j = 0;
    while (i < existing.length || j < adjustments.length) {
      const next = j >= adjustments.length || (i < existing.length && existing[i]!.end <= adjustments[j]!.end)
        ? existing[i++]!
        : adjustments[j++]!;
      const last = merged.at(-1);
      if (last && last.end === next.end) last.adjustmentPt += next.adjustmentPt;
      else merged.push({ end: next.end, adjustmentPt: next.adjustmentPt });
    }
    seg.punctuationCompressions = Object.freeze(merged.map((entry) => Object.freeze(entry)));
  }
}
