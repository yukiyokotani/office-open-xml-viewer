import { compatOf } from '../layout/compat-profile.js';
import { rubyCellOf } from './ruby-cell.js';
import { checkedMetadataUtf16Work, checkedPrefixWorkTotal } from './prefix-work-budget.js';
import { segmentsHaveRtl } from '../bidi-line.js';
import type { ParagraphLayoutContext } from '../layout-context.js';
import { wordKerningApplies } from '../layout/line-compatibility.js';
import { independentTextShapeRequest, sliceTextShapeRequest, textShapeRequestAtStart, type ParagraphLayoutSource, type TextLayoutService, type TextShapeRequest, type TextShapeResult } from '../layout/text.js';
import type { BalancedRunSpacingDoubles } from './balanced-run-spacing.js';
import { segmentPiece } from './east-asian-autospace.js';
import { segmentPunctuationRange } from './language-parts.js';
import type { LayoutSeg, LayoutTextSeg, LineLayoutEnvironment } from './model.js';

/** WORD_FIRST_OWNER_CLOSING_PAIR_ADVANCE: two adjoining full-width marks
 * whose runs are both kerned close by half the cell of one of them
 * (firstHalves), where the faces of both close pairs (faceClosesPairs). The
 * first scalar's complete request owns the selected cell and the unchanged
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
 * not before a closing mark or stop. */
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
  if (!closing && !OPENING.has(first) && !(before === 'japanese' || before === 'traditional' && OPENING.has(second))) return false;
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

/** The marks a platform may close by itself (CSS Text 4 text-spacing-trim). */
const TRIMMED = new Set([...OPENING, ...CLOSING, ...STOPS, ...MIDDLE, ...'〖〗〘〙\u3000']);

/** A segment whose marks can pair: ordinary text. */
function ordinary(segment: LayoutSeg | undefined): segment is LayoutTextSeg {
  return !(!segment || !('text' in segment) || !segment.text || !segment.textShapeRequest || !segment.textLayoutService
    || segment.metricOnly || rubyCellOf(segment) || segment.tateChuYoko
    || segment.optionalHyphen || segment.optionalHyphenGlyph
    || segment.fitTextRegionIndex !== undefined || segment.fitTextPerGapPx !== undefined
    || (segment.charScale !== undefined && segment.charScale !== 1)
    || segment.vertAlign || segment.position);
}

/** w:kern applies to the segment's run (§17.3.2.19). */
const kerned = (segment: LayoutTextSeg): boolean =>
  segment.textShapeRequest!.kerning ?? wordKerningApplies(segment.fontSize, segment.kerning);

/** Equal up to round-off. The slack of a line fit (lineFitSlackPx) is too wide
 * here: it grows with the width, so a cell Canvas measures as 9.00006px would
 * equal one of 9px while the difference of the two is no zero adjustment, and
 * an adjusted mark is painted apart from the pair the platform closes. */
const equal = (a: number, b: number) => Number.isFinite(a) && Number.isFinite(b) && Math.abs(a - b) <= 1e-9;

/** The w:eastAsia language of the mark at `offset`. */
const markLanguage = (segment: LayoutTextSeg, offset: number): string | null | undefined =>
  segment.languageRanges === undefined ? segment.textShapeRequest!.eastAsiaLanguage
    : segmentPunctuationRange(segment, offset)?.langEastAsia;

/** Marks that lend nothing on demand, by the offset after them. */
type SpentMarks = Map<LayoutTextSeg, Set<number>>;

function dropCapacities(spent: SpentMarks): void {
  for (const [segment, ends] of spent) {
    const capacities = segment.punctuationCompressionCapacities?.filter((entry) => !ends.has(entry.end));
    segment.punctuationCompressionCapacities = capacities?.length ? Object.freeze(capacities) : undefined;
  }
}

/** Whether the closed half belongs to the seam between the marks, so that a
 * line end between them undoes it: before an opening mark, unless the first
 * is a closing mark or stop below mode 15, which keeps half its cell there.
 * Upright vertical runs keep it with the first mark in every case. */
const closesAtSeam = (first: string, second: string, segment: LayoutTextSeg, survives: boolean): boolean =>
  OPENING.has(second) && !(survives && firstHalves(first)) && !segment.verticalRun;

/** Run spacing, twice where `doubles` says so
 * (WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH), and grid delta of the cell of the
 * mark at `offset` (pt). */
const addedToCellPt = (segment: LayoutTextSeg, offset: number, environment: LineLayoutEnvironment,
  doubles: BalancedRunSpacingDoubles | undefined): number =>
  (segment.charSpacing ?? 0) + (doubles?.(segment, offset, offset + 1) ? segment.balancedRunSpacingPt ?? 0 : 0)
  + (segment.snapToCharacterGrid === false ? 0 : environment.linesAndCharsDeltaPt ?? 0);

/** The second mark of a pair closed at its seam (closesAtSeam) carries the
 * half. Where that is half of the first mark's cell, the second mark can stand
 * alone in a smaller size and give room on demand as well, more than its own
 * segment is wide: on a closed line the half then moves to the segment of the
 * first mark, which has the room. */
export function settleClosedPairs(line: readonly LayoutSeg[], scale: number): void {
  for (let index = 1; index < line.length; index++) {
    const first = line[index - 1]!, second = line[index]!;
    if (!('text' in first) || !('text' in second) || !((second.autoSpaceLeadingPx ?? 0) < 0)
      || !((second.measuredWidth ?? 0) < 0) || !firstHalves(first.text.at(-1) ?? '')) continue;
    const gapPx = second.autoSpaceLeadingPx!, end = first.text.length;
    const compressions = first.punctuationCompressions ?? [];
    const settled = compressions.at(-1)?.end === end ? compressions.at(-1)! : undefined;
    first.punctuationCompressions = Object.freeze([...(settled ? compressions.slice(0, -1) : compressions),
      Object.freeze({ end, adjustmentPt: (settled?.adjustmentPt ?? 0) + gapPx / scale })]);
    first.measuredWidth = Math.max(0, (first.measuredWidth ?? 0) + gapPx);
    second.autoSpaceLeadingPx = 0;
    second.measuredWidth = (second.measuredWidth ?? 0) - gapPx;
  }
}

/** Whether a pair gives half the cell of its first mark, the blank after a
 * closing mark or stop, or else of its second mark, the blank before that. */
const firstHalves = (first: string): boolean => CLOSING.has(first) || STOPS.has(first);

/** The mark whose half a pair gives lends none of it on demand. */
function spendPair(spent: SpentMarks, segment: LayoutTextSeg, end: number, next: LayoutTextSeg | undefined): void {
  const [owner, mark] = firstHalves(segment.text[end - 1]!) ? [segment, end]
    : end < segment.text.length ? [segment, end + 1] : [next!, 1];
  const ends = spent.get(owner);
  if (ends) ends.add(mark);
  else spent.set(owner, new Set([mark]));
}

/** Divide segments between two marks where the text service cannot set the
 * pair as one string: where the closed half belongs to the seam
 * (closesAtSeam), and where Canvas closes a pair by itself, as it does for
 * faces with the halt or chws features, kerned or not, though the rule keeps
 * the pair apart or gives another half. (A closing mark or stop before any but an
 * opening mark is left as Canvas sets it, without measuring its face.) */
function divideMarkPairs(environment: LineLayoutEnvironment, segments: LayoutSeg[], survives: boolean,
  doubles: BalancedRunSpacingDoubles | undefined): void {
  for (let index = 0; index < segments.length; index++) {
    const segment = segments[index];
    if (!ordinary(segment) || segment.verticalRun) continue;
    const request = segment.textShapeRequest!, service = segment.textLayoutService!, kern = kerned(segment);
    const advance = (start: number, end: number): number =>
      service.shape({ ...sliceTextShapeRequest(request, start, end), measure: true, clusterGeometry: false }).advancePt;
    const splits: Array<{ at: number; gapPt?: number; firstPt?: number }> = [];
    for (let at = 1; at < segment.text.length; at++) {
      const first = segment.text[at - 1]!, second = segment.text[at]!;
      if (!TRIMMED.has(first) || !TRIMMED.has(second)) continue;
      let closes = kern && pairCloses(first, markLanguage(segment, at - 1), second, markLanguage(segment, at));
      const atSeam = closesAtSeam(first, second, segment, survives);
      if (closes && segment.punctuationCompressions?.some((mark) => mark.end === at)) continue;
      // Only spacing or a grid delta, half of which goes with the cell, parts
      // such a pair from what Canvas closes.
      if (closes && !OPENING.has(second) && equal(addedToCellPt(segment, at - 1, environment, doubles), 0)) continue;
      const cells = advance(at - 1, at) + advance(at, at + 1);
      const nativePt = advance(at - 1, at + 1) - cells;
      // Two full-width cells: a proportional face keeps its own pair kerning,
      // but not the half em Canvas trims from its narrow marks as well.
      if (!equal(cells, 2 * segment.fontSize) && !equal(nativePt, -segment.fontSize / 2)) continue;
      closes &&= faceClosesPairs(service, segment, at - 1);
      if (!equal(nativePt, 0)) {
        const halfPt = closes ? -(segment.fontSize + addedToCellPt(segment, at - 1, environment, doubles)) / 2 : 0;
        splits.push(atSeam ? { at, gapPt: halfPt } : { at, gapPt: 0, firstPt: halfPt });
      } else if (closes && atSeam) splits.push({ at });
    }
    if (splits.length === 0) continue;
    const bounds = [0, ...splits.map((split) => split.at), segment.text.length];
    const pieces = bounds.slice(1).map((end, i) => segmentPiece(segment, bounds[i]!, end));
    const spent: SpentMarks = new Map();
    splits.forEach(({ gapPt, firstPt = 0 }, i) => {
      if (gapPt === undefined) return;
      const piece = pieces[i]!, end = piece.text.length;
      pieces[i + 1]!.autoSpaceBeforePt = gapPt;
      if (firstPt < 0) piece.punctuationCompressions = Object.freeze([...(piece.punctuationCompressions ?? []), { end, adjustmentPt: firstPt }]);
      if (gapPt + firstPt < 0) spendPair(spent, piece, end, pieces[i + 1]);
    });
    dropCapacities(spent);
    segments.splice(index, 1, ...pieces);
    index += pieces.length - 1;
  }
}

/** Whether the face that draws the mark at `offset` closes pairs at all: one
 * whose 「 is as wide as its ideographic cell. */
function faceClosesPairs(service: TextLayoutService, segment: LayoutTextSeg, offset: number): boolean {
  const mark = sliceTextShapeRequest(segment.textShapeRequest!, offset, offset + 1);
  const advance = (text: string): number => service.shape({ ...independentTextShapeRequest(mark, text),
    fontHint: 'eastAsia', measure: true, clusterGeometry: false }).advancePt;
  return equal(advance('「'), advance('一'));
}

/** Whether named families of the span's route draw both marks and the
 * ideographic cell. Judged cluster by cluster, which needs no Canvas `lang`:
 * a browser without it (WebKit) closes the same pairs. */
function namedFaceDrawsPair(service: TextLayoutService, pair: string, span: TextShapeResult['spans'][number]): boolean {
  return [...pair, '一'].every((text) => service.namedFamilyDrawsCluster?.({
    text, fontRoute: span.fontRoute, weight: span.font.weight, style: span.font.style,
  }) === true);
}

/** Whether the platform closes the pair where it is one string, in a face no
 * name proves: divideMarkPairs keeps that pair closed within a segment, so a
 * change of format between the two marks must not open it. */
function platformClosesPair(service: TextLayoutService, first: TextShapeRequest, pair: string): boolean {
  const advance = (request: TextShapeRequest): number =>
    service.shape({ ...request, measure: true, clusterGeometry: false }).advancePt;
  return equal(advance(independentTextShapeRequest(first, pair)) - advance(first)
    - advance(independentTextShapeRequest(first, pair[1]!)), -first.fontSizePt / 2);
}

export function retainClosingPairAdvances(environment: LineLayoutEnvironment, segments: LayoutSeg[],
  doubles?: BalancedRunSpacingDoubles): void {
  if (!environment.closingPairAdvanceAdmitted
    || !compatOf(environment).firstOwnerClosingPairAdvance) return;
  const service = environment.layoutServices?.text;
  if (!service?.acquireContextualAdvances || !service.namedFamilyDrawsCluster) return;
  const survives = compatOf(environment).closedPairSurvivesLineEnd;
  divideMarkPairs(environment, segments, survives, doubles);
  const groups: Array<{ segment: LayoutTextSeg; next?: LayoutTextSeg; ranges: Array<{ start: number; end: number }>; pairs: string[] }> = [];
  for (let index = 0; index < segments.length; index++) {
    const segment = segments[index];
    if (!ordinary(segment) || !kerned(segment) || segment.textLayoutService !== service) continue;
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
        if (ordinary(next) && kerned(next) && next.textLayoutService === service && next.autoSpaceBeforePt === undefined) {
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
    // Four short A/C/P/B shape metadata keys, two of a second mark that gives
    // the half across a seam, two of the mark before, and one named-family
    // drawing proof for each pair; two cells (faceClosesPairs) for each face of
    // the segment and for the one after it, at most two for each pair. Charge
    // the whole route/tuple descriptor for each, even on cache hits.
    const shapeWork = shortWork + originalWork + routeWork;
    const pairWork = checkedPrefixWorkTotal(8 * shapeWork, routeWork + 5 * 6 + 10); // short source units + escaped key text
    const faceWork = checkedPrefixWorkTotal(2 * shapeWork * Math.min(group.ranges.length, plan.shape.spans.length + 1), 0);
    const proofWork = pairWork === undefined || faceWork === undefined ? undefined
      : checkedPrefixWorkTotal(pairWork * group.ranges.length, faceWork);
    const total = proofWork === undefined ? undefined : checkedPrefixWorkTotal(plan.additionalWorkUtf16, proofWork);
    if (total === undefined) return;
    plan.additionalWorkUtf16 = total;
  }
  // A pair no named face of its planned route draws (a generic family, or an
  // absent face whose fallback paints) cannot become a positive receipt.
  // Reject that whole optional acquisition before spending native prefix
  // work; the drawing proof is repeated on the receipt's own span below.
  // Without it, two segments keep closed what the platform closes in one.
  const admitted = ({ segment, ranges, pairs }: (typeof groups)[number], j: number, span: TextShapeResult['spans'][number] | undefined): boolean =>
    pairFaceIdentified(span) && namedFaceDrawsPair(service, pairs[j]!, span!)
      || ranges[j]!.end === segment.text.length && platformClosesPair(service,
        sliceTextShapeRequest(segment.textShapeRequest!, ranges[j]!.start, ranges[j]!.end), pairs[j]!);
  if (!groups.some((group, i) => {
    const plan = plans[i]!;
    let spanIndex = 0;
    return group.ranges.some((range, j) => {
      while (spanIndex < plan.shape!.spans.length && plan.shape!.spans[spanIndex]!.end <= range.start) spanIndex++;
      return admitted(group, j, plan.shape!.spans[spanIndex]);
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
  const spent: SpentMarks = new Map();
  for (let i = 0; i < groups.length; i++) {
    const { segment, next, ranges, pairs } = groups[i]!, receipt = receipts[i]!;
    const request = segment.textShapeRequest!;
    const adjustments: Array<{ end: number; adjustmentPt: number }> = [];
    const facesClose = new Map<TextShapeResult['spans'][number], boolean>();
    let spanIndex = 0;
    for (let j = 0; j < ranges.length; j++) {
      const range = ranges[j]!, pair = pairs[j]!;
      while (spanIndex < receipt.shape.spans.length && receipt.shape.spans[spanIndex]!.end <= range.start) spanIndex++;
      const span = receipt.shape.spans[spanIndex];
      if (!span || span.start > range.start || span.end < range.end) continue;
      // The pair and the ideographic cell must be drawn by a named face of
      // the span's route (core createNamedFamilyOracle), in the language of
      // the route they are measured and painted through: the comparands
      // below then measure that face, never an unidentified fallback, whose
      // pairs close only where the platform closes them.
      if (!admitted(groups[i]!, j, span)) continue;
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
      // Every mark must be shaped in the span's face and language, the
      // ideograph in its face. A route's identity says more than that: text
      // of other characters can get other fallback families after the face
      // that draws it.
      const sameFace = (shape: TextShapeResult) => shape.spans.length === 1
        && shape.spans[0]!.font.resolvedFamily === span.font.resolvedFamily
        && shape.spans[0]!.font.resourceIdentity === span.font.resourceIdentity
        && shape.spans[0]!.font.weight === span.font.weight && shape.spans[0]!.font.style === span.font.style;
      const same = (shape: TextShapeResult) => sameFace(shape)
        && shape.spans[0]!.fontRoute.lang === span.fontRoute.lang;
      if (![a, p, b].every(same) || !sameFace(c) || !(a.advancePt > 0 && c.advancePt > 0 && b.advancePt > 0)
        || !equal(a.advancePt, c.advancePt)) continue;
      const seam = range.end === segment.text.length;
      let faceCloses = facesClose.get(span);
      if (faceCloses === undefined) facesClose.set(span, faceCloses = faceClosesPairs(service, segment, range.start));
      if (!faceCloses || seam && !faceClosesPairs(service, next!, 0)) continue;
      // The platform leaves the pair alone or has already closed it by half a
      // cell, before or after the seam between the two glyphs.
      // Marks of two segments are shaped apart.
      const nativePt = seam ? a.advancePt : p.advancePt - b.advancePt, clusterPt = receipt.clusters[j]!.advancePt;
      if (!equal(nativePt, a.advancePt) && !equal(nativePt, c.advancePt / 2)) continue;
      if (!equal(clusterPt, a.advancePt) && !equal(clusterPt, nativePt)) {
        // What the platform took between the mark before and this one: the
        // prefix widths charge it to this mark.
        const before = range.start > 0 && TRIMMED.has(segment.text[range.start - 1]!)
          ? acquire(sliceTextShapeRequest(request, range.start - 1, range.end)).advancePt
            - acquire(sliceTextShapeRequest(request, range.start - 1, range.start)).advancePt - a.advancePt : 0;
        if (!equal(clusterPt, a.advancePt + before) && !equal(clusterPt, nativePt + before)) continue;
      }
      // Half of the cell with the spacing and the grid delta it carries.
      const firstPt = c.advancePt + addedToCellPt(segment, range.start, environment, doubles);
      const atSeam = seam && closesAtSeam(pair[0]!, pair[1]!, segment, survives);
      let halfPt = firstPt / 2;
      if (seam && !firstHalves(pair[0]!)) {
        const second = sliceTextShapeRequest(next!.textShapeRequest!, 0, 1);
        const cellPt = acquire({ ...independentTextShapeRequest(second, '一'), fontHint: 'eastAsia' }).advancePt;
        if (!equal(acquire(second).advancePt, cellPt)) continue;
        halfPt = (cellPt + addedToCellPt(next!, 0, environment, doubles)) / 2;
        // (An upright vertical run keeps the half with the first mark.)
        if (!atSeam) halfPt = Math.min(halfPt, firstPt);
      }
      const adjustmentPt = c.advancePt - nativePt - halfPt;
      if (atSeam) next!.autoSpaceBeforePt = adjustmentPt;
      else if (!equal(adjustmentPt, 0)) adjustments.push({ end: range.end, adjustmentPt });
      spendPair(spent, segment, range.end, next);
    }
    if (adjustments.length) segment.punctuationCompressions = Object.freeze([
      ...(segment.punctuationCompressions ?? []), ...adjustments,
    ].sort((a, b) => a.end - b.end).map(a => Object.freeze(a)));
  }
  dropCapacities(spent);
}
