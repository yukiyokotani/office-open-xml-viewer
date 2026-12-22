import { compatOf } from '../layout/compat-profile.js';
import { rubyCellOf } from './ruby-cell.js';
import { checkedMetadataUtf16Work, checkedPrefixWorkTotal } from './prefix-work-budget.js';
import { segmentsHaveRtl } from '../bidi-line.js';
import type { ParagraphLayoutContext } from '../layout-context.js';
import { wordKerningApplies } from '../layout/line-compatibility.js';
import { independentTextShapeRequest, sliceTextShapeRequest, textShapeRequestAtStart, type ParagraphLayoutSource, type TextShapeResult } from '../layout/text.js';
import { fitsLineWidth } from './fit-search.js';
import { segmentPunctuationRange } from './language-parts.js';
import type { LayoutSeg, LayoutTextSeg, LineLayoutEnvironment } from './model.js';

/** WORD_FIRST_OWNER_CLOSING_PAIR_ADVANCE: of two adjoining full-width marks
 * whose runs are both kerned, the first takes half its cell. The first
 * scalar's complete request owns the selected cell and the unchanged
 * native/contextual advance. A pair no named face of its route draws and
 * prior reductions keep their geometry. */
const OPENING = new Set([...'「『（【［｛〔〈《“‘']);
const CLOSING = new Set([...'」』）】］｝〕〉》”’']);
const STOPS = new Set([...'、。，．']);
const MIDDLE = new Set([...'・：；']);

/** The East Asian language of a mark, as far as the pairs depend on it: null
 * (no w:eastAsia) takes the Japanese library default. Brackets pair in every
 * language but Korean; stops and middle marks only in Japanese and Chinese,
 * and in traditional Chinese, whose stops stand in the middle of the cell,
 * only as the second mark. */
function pairLanguage(language: string | null | undefined): 'japanese' | 'traditional' | 'korean' | 'other' {
  const tag = language?.toLowerCase() ?? 'ja';
  if (/^ko\b/u.test(tag)) return 'korean';
  if (/^zh-(?:.*-)?(?:tw|hk|mo|hant)\b/u.test(tag)) return 'traditional';
  return /^(?:ja|zh)\b/u.test(tag) ? 'japanese' : 'other';
}

/** Whether two adjoining marks close up, each in the language of its run. */
function pairCloses(first: string, firstLanguage: string | null | undefined,
  second: string, secondLanguage: string | null | undefined): boolean {
  const before = pairLanguage(firstLanguage), after = pairLanguage(secondLanguage);
  if (before === 'korean' || after === 'korean') return false;
  const closing = CLOSING.has(first), stop = STOPS.has(first);
  if (!closing && before !== 'japanese' && !OPENING.has(first)) return false;
  if (OPENING.has(second)) return closing || stop || OPENING.has(first) || MIDDLE.has(first);
  return (closing || stop) && (CLOSING.has(second)
    || after !== 'other' && (STOPS.has(second) || MIDDLE.has(second)));
}

/** The low, medium and high Kashida alignments keep every cell; right-to-left
 * paragraphs are not measured. */
export function closingPairScopeApplies(paragraph: ParagraphLayoutSource, context: ParagraphLayoutContext): boolean {
  return !/Kashida$/u.test(paragraph.alignment ?? '') && !context.baseRtl;
}

/** A span whose face can be identified by name: any resolved family but a
 * bare generic keyword. */
function pairFaceIdentified(span: TextShapeResult['spans'][number] | undefined): boolean {
  return span !== undefined && span.font.source !== 'generic';
}

/** A segment whose marks can pair: ordinary kerned text. */
function ordinary(segment: LayoutSeg | undefined): segment is LayoutTextSeg {
  return !(!segment || !('text' in segment) || !segment.text || !segment.textShapeRequest || !segment.textLayoutService
    || segment.metricOnly || rubyCellOf(segment) || segment.tateChuYoko
    || segment.optionalHyphen || segment.optionalHyphenGlyph
    || segment.fitTextRegionIndex !== undefined || segment.fitTextPerGapPx !== undefined
    || (segment.charScale !== undefined && segment.charScale !== 1)
    || segment.vertAlign || segment.position
    || !(segment.textShapeRequest.kerning ?? wordKerningApplies(segment.fontSize, segment.kerning)));
}
const equal = (a: number, b: number) => Number.isFinite(a) && Number.isFinite(b)
  && fitsLineWidth(a, b) && fitsLineWidth(b, a);

/** The w:eastAsia language of the mark at `offset`. */
const markLanguage = (segment: LayoutTextSeg, offset: number): string | null | undefined =>
  segment.languageRanges === undefined ? segment.textShapeRequest!.eastAsiaLanguage
    : segmentPunctuationRange(segment, offset)?.langEastAsia;

function dropCapacity(segment: LayoutTextSeg, end: number): void {
  const capacities = segment.punctuationCompressionCapacities?.filter((entry) => entry.end !== end);
  segment.punctuationCompressionCapacities = capacities?.length ? Object.freeze(capacities) : undefined;
}

export function retainClosingPairAdvances(environment: LineLayoutEnvironment, segments: LayoutSeg[]): void {
  if (!environment.closingPairAdvanceAdmitted
    || !compatOf(environment).firstOwnerClosingPairAdvance) return;
  const service = environment.layoutServices?.text;
  if (!service?.acquireContextualAdvances || !service.namedFamiliesDraw) return;
  const groups: Array<{ segment: LayoutTextSeg; next?: LayoutTextSeg; ranges: Array<{ start: number; end: number }>; pairs: string[] }> = [];
  for (let index = 0; index < segments.length; index++) {
    const segment = segments[index];
    if (!ordinary(segment) || segment.textLayoutService !== service) continue;
    const ranges: Array<{ start: number; end: number }> = [], pairs: string[] = [];
    let compressionIndex = 0;
    let following: LayoutTextSeg | undefined;
    for (let start = 0; start < segment.text.length; start++) {
      const first = segment.text[start]!;
      if (!OPENING.has(first) && !CLOSING.has(first) && !STOPS.has(first) && !MIDDLE.has(first)) continue;
      let second = segment.text[start + 1];
      let secondLanguage = second === undefined ? undefined : markLanguage(segment, start + 1);
      if (second === undefined) {
        const next = segments[index + 1];
        if (ordinary(next) && next.textLayoutService === service) {
          following = next;
          second = next.text[0];
          secondLanguage = markLanguage(next, 0);
        }
      }
      const pair = first + (second ?? '');
      while (compressionIndex < (segment.punctuationCompressions?.length ?? 0)
        && segment.punctuationCompressions![compressionIndex]!.end < start + 1) compressionIndex++;
      if (second === undefined || !pairCloses(first, markLanguage(segment, start), second, secondLanguage)
        || segment.punctuationCompressions?.[compressionIndex]?.end === start + 1) continue;
      ranges.push({ start, end: start + 1 }); pairs.push(pair);
    }
    if (ranges.length) groups.push({ segment, next: following, ranges, pairs });
  }
  if (!groups.length || segmentsHaveRtl(segments)) return;
  // One atomic optional batch preflights ALL prefix/key work before native or
  // drawing proofs. No full-source all-grapheme acquisition and no new
  // prefix cache. Refusal keeps every source advance unchanged.
  // Metadata planning itself is bounded before its shape keys are built.
  // One possible resolver/key operation per source unit is a conservative
  // bound; cache hits count. No full context is serialized per short request.
  const plans: Array<{ additionalWorkUtf16: number; shape?: TextShapeResult }> = [];
  let planningWork = 0;
  for (const group of groups) {
    const { text: _text, substituteContext: _context, ...metadata } = group.segment.textShapeRequest!;
    const metadataWork = checkedMetadataUtf16Work({ ...metadata, measure: false, clusterGeometry: false });
    const work = metadataWork === undefined ? undefined : checkedPrefixWorkTotal(group.segment.text.length,
      metadataWork * Math.max(1, group.segment.text.length));
    const contextWork = work === undefined ? undefined : checkedPrefixWorkTotal(work, group.segment.textShapeRequest!.substituteContext?.text.length ?? group.segment.text.length);
    const next = contextWork === undefined ? undefined : checkedPrefixWorkTotal(planningWork, contextWork);
    if (next === undefined) return;
    planningWork = next;
    plans.push({ additionalWorkUtf16: contextWork! });
  }
  for (let i = 0; i < groups.length; i++) {
    const group = groups[i]!, request = group.segment.textShapeRequest!, plan = plans[i]!;
    plan.shape = service.shape({ ...request, measure: false, clusterGeometry: false });
    const { text: _text, substituteContext: _context, ...metadata } = request;
    const shortWork = checkedMetadataUtf16Work({ ...metadata, measure: true, clusterGeometry: false, fontHint: 'eastAsia' });
    const originalWork = checkedMetadataUtf16Work(metadata);
    if (shortWork === undefined || originalWork === undefined) return;
    let routeWork = 0;
    for (const span of plan.shape.spans) {
      // Every span's route and tuple enter the planning bound before any
      // drawing proof. The actual route/tuple is still validated from the
      // receipt.
      const dataWork = checkedMetadataUtf16Work({ route: span.fontRoute,
        requestedFamily: span.font.requestedFamily, resourceIdentity: span.font.resourceIdentity,
        weight: span.font.weight, style: span.font.style });
      const next = dataWork === undefined ? undefined : checkedPrefixWorkTotal(routeWork, dataWork);
      if (next === undefined) return;
      routeWork = next;
    }
    // Four short A/C/P/B shape metadata keys and one named-family drawing
    // proof. Charge the whole route/tuple descriptor for each, even on cache
    // hits.
    const proofWork = checkedPrefixWorkTotal(4 * (shortWork + originalWork),
      5 * routeWork + 5 * 6 + 5); // five short source units + escaped key text
    const total = proofWork === undefined ? undefined : checkedPrefixWorkTotal(plan.additionalWorkUtf16,
      proofWork * group.ranges.length);
    if (total === undefined) return;
    plan.additionalWorkUtf16 = total;
  }
  // A pair no named face of its planned route draws (a generic family, or an
  // absent face whose fallback paints) cannot become a positive receipt.
  // Reject that whole optional acquisition before spending native prefix
  // work; the drawing proof is repeated on the receipt's own span below.
  if (!groups.some((group, i) => {
    const plan = plans[i]!;
    let spanIndex = 0;
    return group.ranges.some((range, j) => {
      while (spanIndex < plan.shape!.spans.length && plan.shape!.spans[spanIndex]!.end <= range.start) spanIndex++;
      const span = plan.shape!.spans[spanIndex];
      return pairFaceIdentified(span) && service.namedFamiliesDraw!({ text: group.pairs[j]! + '一',
        fontRoute: span!.fontRoute, weight: span!.font.weight, style: span!.font.style });
    });
  })) return;
  const batch = groups.map((g, i) => ({ request: g.segment.textShapeRequest!, ranges: g.ranges,
    additionalWorkUtf16: plans[i]!.additionalWorkUtf16 }));
  const receipts = service.acquireContextualAdvances(batch);
  if (!receipts || receipts.length !== groups.length || receipts.some((r, i) => r.clusters.length !== groups[i]!.ranges.length
    || !Number.isFinite(r.shape.advancePt)
    || r.shape.spans.length !== plans[i]!.shape!.spans.length
    || r.shape.spans.some((span, j) => {
      const planned = plans[i]!.shape!.spans[j]!;
      return span.start !== planned.start || span.end !== planned.end || span.text !== planned.text
        || span.fontRoute.fingerprint !== planned.fontRoute.fingerprint
        || span.fontRoute.familyList !== planned.fontRoute.familyList || span.fontRoute.scope !== planned.fontRoute.scope
        || span.font.resourceIdentity !== planned.font.resourceIdentity
        || span.font.resolvedFamily !== planned.font.resolvedFamily || span.font.requestedFamily !== planned.font.requestedFamily
        || span.font.weight !== planned.font.weight || span.font.style !== planned.font.style;
    })
    || r.clusters.some((c, j) => !Number.isFinite(c.offsetPt) || !Number.isFinite(c.advancePt) || c.range.start !== groups[i]!.ranges[j]!.start || c.range.end !== groups[i]!.ranges[j]!.end))) return;
  for (let i = 0; i < groups.length; i++) {
    const { segment, next, ranges, pairs } = groups[i]!, receipt = receipts[i]!;
    const request = segment.textShapeRequest!;
    const adjustments: Array<{ end: number; adjustmentPt: number }> = [];
    let spanIndex = 0;
    for (let j = 0; j < ranges.length; j++) {
      const range = ranges[j]!, pair = pairs[j]!;
      while (spanIndex < receipt.shape.spans.length && receipt.shape.spans[spanIndex]!.end <= range.start) spanIndex++;
      const span = receipt.shape.spans[spanIndex];
      if (!span || span.start > range.start || span.end < range.end || !pairFaceIdentified(span)) continue;
      // The pair and the ideographic cell must be drawn by a named face of
      // the span's route (core createNamedFamilyOracle), in the language of
      // the route they are measured and painted through: the comparands
      // below then measure that face, never an unidentified fallback.
      if (!service.namedFamiliesDraw({ text: pair + '一', fontRoute: span.fontRoute,
        weight: span.font.weight, style: span.font.style })) continue;
      const acquire = (r: typeof request) => service.shape({ ...r, measure: true, clusterGeometry: false });
      const first = sliceTextShapeRequest(request, range.start, range.end);
      // First owner: the cell, pair and follower probes all stand in for the
      // first mark's allocation and are shaped in the language state of the
      // range holding that mark (a seam between the marks or after them
      // changes no comparand); the contextual advance is still checked
      // against the actual first mark below. Without ranges that state is
      // the segment's, as before languages.
      const ranged = request.languageRanges !== undefined;
      const owner = ranged ? first : request;
      const a = acquire(first);
      const c = acquire({ ...independentTextShapeRequest(owner, '一'), fontHint: 'eastAsia' });
      const p = acquire(range.end < request.text.length
        ? ranged ? textShapeRequestAtStart(sliceTextShapeRequest(request, range.start, range.end + 1))
          : sliceTextShapeRequest(request, range.start, range.end + 1)
        : independentTextShapeRequest(owner, pair));
      const b = acquire(independentTextShapeRequest(owner, pair[1]!));
      // Every mark must be shaped through the span's route, whose identity
      // includes its language, and the ideograph through its face: its own
      // route orders the fallback families by the regional language.
      const sameFace = (shape: TextShapeResult) => shape.spans.length === 1
        && shape.spans[0]!.font.resolvedFamily === span.font.resolvedFamily
        && shape.spans[0]!.font.resourceIdentity === span.font.resourceIdentity
        && shape.spans[0]!.font.weight === span.font.weight && shape.spans[0]!.font.style === span.font.style;
      const same = (shape: TextShapeResult) => sameFace(shape)
        && shape.spans[0]!.fontRoute.fingerprint === span.fontRoute.fingerprint;
      if (![a, p, b].every(same) || !sameFace(c) || !(a.advancePt > 0 && c.advancePt > 0 && b.advancePt > 0)
        || !equal(a.advancePt, c.advancePt) || !equal(p.advancePt - b.advancePt, a.advancePt)
        || !equal(receipt.clusters[j]!.advancePt, a.advancePt)) continue;
      // Half of the cell with the spacing and the grid delta it carries.
      const addedPt = (segment.charSpacing ?? 0) + (segment.snapToCharacterGrid === false ? 0 : environment.linesAndCharsDeltaPt ?? 0);
      adjustments.push({ end: range.end, adjustmentPt: c.advancePt / 2 - a.advancePt - addedPt / 2 });
      // That half is the blank before an opening second mark, or the one after
      // the first: it is given, and the mark lends none of it on demand.
      if (!OPENING.has(pair[1]!)) dropCapacity(segment, range.end);
      else if (range.end < segment.text.length) dropCapacity(segment, range.end + 1);
      else dropCapacity(next!, 1);
    }
    if (adjustments.length) segment.punctuationCompressions = Object.freeze([
      ...(segment.punctuationCompressions ?? []), ...adjustments,
    ].sort((a, b) => a.end - b.end).map(a => Object.freeze(a)));
  }
}
