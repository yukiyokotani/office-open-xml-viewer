import {
  canvasFontRouteFaces,
  canvasFontRouteWithLanguage,
  graphemeClusterOffsets,
  type CanvasFontRoute,
} from '@silurus/ooxml-core';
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
 * laid out: only lines that run in the physical horizontal direction
 * (LineLayoutEnvironment.horizontalLineFlow, the flow of the story actually
 * entered, so a rotated table cell is excluded in its intrinsic measurement
 * too). It was measured in such lines only; its doubled spacing and its
 * automatic gap apply there alone.
 */
export function balancedRunSpacingFlows(
  environment: Pick<LineLayoutEnvironment, 'horizontalLineFlow'>,
): boolean {
  return environment.horizontalLineFlow === true;
}

type EmGlyphJudge = (fontRoute: CanvasFontRoute, weight: number, style: FontStyle, grapheme: string) => boolean;

/** Judges em-glyph characters by the face that draws them. Every advance is
 * measured through that face's own route, as glyph advances without spacing
 * or kerning; the service keeps them in its bounded measurement cache, and
 * the judge remembers each face and grapheme, so a paragraph costs one
 * judgement per distinct grapheme and face. Every kana of the face must be
 * one em wide. */
function emGlyphJudge(
  service: Pick<TextLayoutService, 'routeAdvancePt'>,
  fontSizePt: number,
): EmGlyphJudge {
  const routeAdvancePt = service.routeAdvancePt?.bind(service);
  if (!routeAdvancePt) return () => false;
  const faces = new Map<string, boolean>();
  const glyphs = new Map<string, boolean>();
  let lastRoute: CanvasFontRoute | undefined;
  let lastWeight = 0;
  let lastStyle: FontStyle | undefined;
  let face = '';
  return (fontRoute, weight, style, grapheme) => {
    if (fontRoute !== lastRoute || weight !== lastWeight || style !== lastStyle) {
      lastRoute = fontRoute;
      lastWeight = weight;
      lastStyle = style;
      face = JSON.stringify([fontRoute.fingerprint, fontRoute.lang ?? null, weight, style]);
    }
    const key = `${face}${grapheme}`;
    const known = glyphs.get(key);
    if (known !== undefined) return known;
    const advancePt = (text: string) => routeAdvancePt({ text, fontRoute, fontSizePt, weight, style });
    let kanaEmWide = faces.get(face);
    if (kanaEmWide === undefined) {
      // The whole probe first: a face with proportional kana fails there
      // with one measurement. Only a face whose kana add up to one em each
      // has every kana measured on its own.
      kanaEmWide = wordBalancedRunSpacingEmWide(
        advancePt(WORD_BALANCED_RUN_SPACING_KANA_PROBE) / WORD_BALANCED_RUN_SPACING_KANA_PROBE.length, fontSizePt)
        && [...WORD_BALANCED_RUN_SPACING_KANA_PROBE].every((kana) => wordBalancedRunSpacingEmWide(advancePt(kana), fontSizePt));
      faces.set(face, kanaEmWide);
    }
    const double = kanaEmWide && wordBalancedRunSpacingEmWide(advancePt(grapheme), fontSizePt);
    glyphs.set(key, double);
    return double;
  };
}

/** Whether the grapheme cluster `[start, end)` of a segment takes its run
 * spacing twice (WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH). Shared by the
 * spacing pass and the automatic gap, so both read one judgement. */
export type BalancedRunSpacingDoubles = (segment: LayoutTextSeg, start: number, end: number) => boolean;

/** One judge per paragraph build: its memo is shared by every segment. */
export function balancedRunSpacingDoubles(): BalancedRunSpacingDoubles {
  const judges = new Map<TextLayoutService, Map<number, EmGlyphJudge>>();
  let lastSegment: LayoutTextSeg | undefined;
  let parts: ReturnType<typeof segmentLanguageParts>;
  let partIndex = 0;
  const routes = new Map<string | undefined, CanvasFontRoute>();
  return (segment, start, end) => {
    if (segment.balancedRunSpacingPt === undefined || start >= end) return false;
    const kind = wordBalancedRunSpacingClass(segment.text.codePointAt(start)!);
    if (kind !== 'em-glyph') return kind === 'double';
    const service = segment.textLayoutService;
    const route = segment.fontRoute;
    if (!service || !route) return false;
    const request = segment.textShapeRequest;
    const fontSizePt = request?.fontSizePt ?? segment.fontSize;
    let bySize = judges.get(service);
    if (!bySize) judges.set(service, bySize = new Map());
    let judge = bySize.get(fontSizePt);
    if (!judge) bySize.set(fontSizePt, judge = emGlyphJudge(service, fontSizePt));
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
): void {
  for (const seg of segs) {
    if (!('text' in seg)) continue;
    const spacingPt = seg.balancedRunSpacingPt;
    if (spacingPt === undefined || spacingPt === 0 || seg.text.length === 0) continue;
    const bounds = graphemeClusterOffsets(seg.text);
    const adjustments: { end: number; adjustmentPt: number }[] = [];
    // A mark's on-demand capacity counts half its effective spacing
    // (punctuation-on-demand.ts capacityPx): a doubled mark's capacity
    // records its second spacing.
    const capacities = seg.punctuationCompressionCapacities;
    let capacityIndex = 0;
    let markedCapacities: { end: number; adjustmentPt: number; balancedSpacingPt?: number }[] | undefined;
    for (let index = 0, start = 0; start < seg.text.length; index += 1) {
      const end = bounds[index] ?? seg.text.length;
      if (end <= start) continue;
      if (doubles(seg, start, end)) {
        adjustments.push({ end, adjustmentPt: spacingPt });
        if (capacities) {
          while (capacityIndex < capacities.length && capacities[capacityIndex]!.end < end) capacityIndex += 1;
          if (capacities[capacityIndex]?.end === end) {
            markedCapacities ??= capacities.map((entry) => ({ ...entry }));
            markedCapacities[capacityIndex]!.balancedSpacingPt = spacingPt;
          }
        }
      }
      start = end;
    }
    if (markedCapacities) seg.punctuationCompressionCapacities = Object.freeze(markedCapacities.map((entry) => Object.freeze(entry)));
    if (adjustments.length === 0) continue;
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
