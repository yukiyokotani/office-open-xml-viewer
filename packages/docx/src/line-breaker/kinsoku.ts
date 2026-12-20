import { advanceLineBoundary } from './source-cursor.js';
import { retractLineItems } from './line-admission.js';
import { placedUnitOf } from './ruby-cell.js';
import type { KinsokuRules } from '@silurus/ooxml-core';
import { DEFAULT_KINSOKU_RULES, graphemeClusterOffsets, isCjkBreakChar } from '@silurus/ooxml-core';
import type { TextBreakWindow } from './text-break-window.js';
import { type LayoutImageSeg, type LayoutMathSeg, type LayoutTabSeg, type LayoutTextSeg } from './model.js';
import { isInklessLineItem, type createLineBreakerState } from './break-queue.js';
import { RESET_SLICED_TEXT_MEASUREMENT, protectedNoBreakOffsets, slicedTextMetadata } from './advance.js';
import { hasCJKBreakOpportunity, rebaseSeaBreaks } from './text-runs.js';


export type CrossRunKinsokuRetraction =
  | { readonly kind: 'none' }
  | { readonly kind: 'blocked' }
  | {
    readonly kind: 'retracted';
    readonly tail: LayoutTextSeg;
    /** The items retracted after `tail`, in line order. */
    readonly followers?: readonly LayoutTextSeg[];
  };

/** Queue a retraction ahead of the segment that caused it. */
export function queueRetraction(
  queue: { unshift(segment: LayoutTextSeg): void },
  retraction: Extract<CrossRunKinsokuRetraction, { kind: 'retracted' }>,
): void {
  for (const follower of [...(retraction.followers ?? [])].reverse()) queue.unshift(follower);
  queue.unshift(retraction.tail);
}

type BreakerState = ReturnType<typeof createLineBreakerState>;
type LineItem = BreakerState['currentLine'][number];

/** WORD_KINSOKU_TABLES across a run of U+0020 spaces: the character after
 * the spaces may not begin a line (`start`), the one before them may not end
 * it (`end`). */
export interface SpacedKinsokuEdges {
  readonly start: ReadonlySet<number>;
  readonly end: ReadonlySet<number>;
}

const NO_CODE_POINTS: ReadonlySet<number> = new Set();

/** `spaced` carries WORD_KINSOKU_TABLES members (a paragraph with kinsoku
 * off keeps empty spaced tables, and the placement it had before them). */
function wordTablesApply(spaced: SpacedKinsokuEdges | undefined): spaced is SpacedKinsokuEdges {
  return spaced !== undefined && (spaced.start.size > 0 || spaced.end.size > 0);
}
const spacedEdgesCache = new WeakMap<KinsokuRules, SpacedKinsokuEdges>();

/** The spaced edges `rules` enforce in a pass: only where kinsoku is on, and
 * only in bounded layout. Intrinsic (AutoFit) minima keep breaking at every
 * space (WORD_KINSOKU_TABLES records why). */
export function spacedKinsokuEdges(rules: KinsokuRules, bounded: boolean): SpacedKinsokuEdges | undefined {
  if (!bounded || !rules.enabled
    || (rules.spacedLineStartForbidden === undefined && rules.spacedLineEndForbidden === undefined)) return undefined;
  let edges = spacedEdgesCache.get(rules);
  if (!edges) {
    edges = {
      start: rules.spacedLineStartForbidden ?? NO_CODE_POINTS,
      end: rules.spacedLineEndForbidden ?? NO_CODE_POINTS,
    };
    spacedEdgesCache.set(rules, edges);
  }
  return edges;
}

/** What a retraction needs of its pass. */
export interface KinsokuLine {
  readonly breakerState: BreakerState;
  readonly kinsoku: KinsokuRules;
  /** Present when the pass enforces kinsoku across spaces (spacedKinsokuEdges). */
  readonly spaced?: SpacedKinsokuEdges;
  readonly materializeLatinSpaceCompression: () => void;
  readonly strAdvance: (
    segment: LayoutTextSeg,
    text: string,
    retainTrailingPunctuationCompression?: boolean,
  ) => number;
  /** The advance of `text` before any character-grid allocation. */
  readonly strNaturalAdvance: (segment: LayoutTextSeg, text: string) => number;
  /** The pass's one admission (performAddToLine): the head of a split item
   * is admitted again through it. */
  readonly addToLine: (segment: LineItem, width: number, height: number, ascent: number, descent: number) => void;
}

/** A boundary of the current line: before item `index`, or `offset` UTF-16
 * units into that text item. The line end is `{ index: line.length, offset: 0 }`. */
interface LinePoint {
  readonly index: number;
  readonly offset: number;
}

/** Where the current line can end so that what moves to the next line, and
 * what stays, both keep §17.3.1.16. */
type RetractionPoint = LinePoint | 'none' | 'blocked';

const isText = (item: LineItem | undefined): item is LayoutTextSeg => item !== undefined && 'text' in item;

/** The grapheme cluster boundaries of a line item's text (0 and its length
 * included), computed once per item. */
const clusterBoundaries = new WeakMap<LayoutTextSeg, readonly number[]>();

function boundariesOf(item: LayoutTextSeg): readonly number[] {
  let bounds = clusterBoundaries.get(item);
  if (!bounds) {
    bounds = [0, ...graphemeClusterOffsets(item.text), item.text.length];
    clusterBoundaries.set(item, bounds);
  }
  return bounds;
}

/** The start of the grapheme cluster of `item` that ends at or spans the
 * position before `offset`: a retraction never cuts a cluster (a base with
 * its combining marks or variation selector). */
function clusterStartBefore(item: LayoutTextSeg, offset: number): number {
  // Printable ASCII always breaks at code-unit boundaries (UAX #29),
  // including when the runtime falls back to code point segmentation.
  if (offset === 1) return 0;
  const last = item.text.charCodeAt(offset - 1);
  const previous = item.text.charCodeAt(offset - 2);
  if (last >= 0x20 && last <= 0x7e && previous >= 0x20 && previous <= 0x7e) return offset - 1;
  const bounds = boundariesOf(item);
  let low = 0;
  let high = bounds.length - 1;
  while (low < high) {
    const middle = (low + high + 1) >>> 1;
    if (bounds[middle]! < offset) low = middle;
    else high = middle - 1;
  }
  return bounds[low]!;
}

/** Items the breaker never divides are one unit of the search each: a ruby
 * cell with the fitText regions it shares a segment with (placedUnitOf), a
 * fitText region without ruby (§17.3.2.14) and a tate-chu-yoko cell
 * (§17.3.2.10). */
function sameUnit(left: LayoutTextSeg, right: LayoutTextSeg): boolean {
  const unit = placedUnitOf(left);
  if (unit || placedUnitOf(right)) return unit === placedUnitOf(right);
  return left.fitTextRegionIndex !== undefined && left.fitTextRegionIndex === right.fitTextRegionIndex;
}

function indivisible(item: LayoutTextSeg): boolean {
  return placedUnitOf(item) !== undefined || item.fitTextRegionIndex !== undefined || item.tateChuYoko === true;
}

/** The boundary one unit before `point`: a grapheme cluster of ordinary
 * text, a whole indivisible unit, or an empty text item. Undefined at the
 * line start and before an item that is not text, which no retraction
 * crosses. */
function previousPoint(line: readonly LineItem[], point: LinePoint): LinePoint | undefined {
  if (point.offset > 0) {
    return { index: point.index, offset: clusterStartBefore(line[point.index] as LayoutTextSeg, point.offset) };
  }
  const item = line[point.index - 1];
  if (!isText(item)) return undefined;
  if (indivisible(item)) {
    let start = point.index - 1;
    while (start > 0 && isText(line[start - 1]) && sameUnit(line[start - 1] as LayoutTextSeg, item)) start -= 1;
    return { index: start, offset: 0 };
  }
  return { index: point.index - 1, offset: item.text.length === 0 ? 0 : clusterStartBefore(item, item.text.length) };
}

/** The character that would end the line broken at `point`: the base code
 * point of the last cluster before it. */
function codePointEndingAt(line: readonly LineItem[], point: LinePoint): number | undefined {
  if (point.offset > 0) {
    const item = line[point.index] as LayoutTextSeg;
    return item.text.codePointAt(clusterStartBefore(item, point.offset));
  }
  for (let index = point.index - 1; index >= 0; index -= 1) {
    const item = line[index];
    if (!isText(item)) return undefined;
    if (item.text.length > 0) return item.text.codePointAt(clusterStartBefore(item, item.text.length));
  }
  return undefined;
}

/** First scalar after `point`. Kinsoku classifies it and UAX #29 uses it
 * with the preceding context to decide whether the boundary cuts a cluster. */
function codePointLeadingAt(line: readonly LineItem[], point: LinePoint, next: string): number | undefined {
  for (let index = point.index, offset = point.offset; index < line.length; index += 1, offset = 0) {
    const item = line[index];
    if (!isText(item)) return undefined;
    if (offset < item.text.length) return item.text.codePointAt(offset);
  }
  return next.codePointAt(0);
}

/** The end of the line's text before item `index`, through as many text
 * items as it takes: enough of it to hold the cluster that ends there, which
 * may itself lie in several items (an emoji sequence whose joiner is a
 * segment of its own). */
function textBefore(line: readonly LineItem[], index: number): string {
  let text = '';
  for (let at = index - 1; at >= 0 && text.length < CLUSTER_CONTEXT_UNITS; at -= 1) {
    const item = line[at];
    if (!isText(item)) break;
    text = item.text.slice(-CLUSTER_CONTEXT_UNITS) + text;
  }
  return text;
}

/** UTF-16 units of context that decide whether text continues a cluster:
 * longer than any cluster of ordinary text (an emoji joiner sequence, a base
 * with its marks). */
const CLUSTER_CONTEXT_UNITS = 64;

function continuationOf(before: string, after: string): number {
  if (before === '') return 0;
  const head = after.slice(0, CLUSTER_CONTEXT_UNITS);
  const end = graphemeClusterOffsets(before + head).find((bound) => bound >= before.length)
    ?? before.length + head.length;
  return end - before.length;
}

/** The length of the prefix of `segment` that belongs to the grapheme
 * cluster ending the line: combining marks, a variation selector or the
 * rest of an emoji sequence that open a run of other formatting. That
 * prefix belongs to the line's last character, not to the text after it. */
export function lineClusterContinuation(line: readonly LineItem[], segment: LayoutTextSeg): number {
  return continuationOf(textBefore(line, line.length), segment.text);
}

/** A boundary between two items lies inside a grapheme cluster when the
 * text after it continues the cluster before it: a variation selector or a
 * combining mark in a run of its own stays with its base. Boundaries inside
 * an item are that item's cluster boundaries already. */
function splitsCluster(line: readonly LineItem[], point: LinePoint, lead: number | undefined): boolean {
  if (point.offset > 0 || lead === undefined || lead < 0x300) return false;
  return continuationOf(textBefore(line, point.index), String.fromCodePoint(lead)) > 0;
}

const WHITESPACE_RE = /\s/u;

/** The line keeps content of its own before item `index`: a list label or
 * an inkless item (an anchor character, a mark metric) is not content. */
function contentBefore(line: readonly LineItem[], index: number): boolean {
  for (let at = index - 1; at >= 0; at -= 1) {
    const item = line[at]!;
    if (!isInklessLineItem(item) && !('listLabel' in item && item.listLabel !== undefined)) return true;
  }
  return false;
}

/** The nearest code unit before `point`, through empty text items, is a
 * U+0020 space: the boundary is a break at a space run. */
function spaceBefore(line: readonly LineItem[], point: LinePoint): boolean {
  if (point.offset > 0) return (line[point.index] as LayoutTextSeg).text.charCodeAt(point.offset - 1) === 0x20;
  for (let index = point.index - 1; index >= 0; index -= 1) {
    const item = line[index];
    if (!isText(item)) return false;
    if (item.text.length > 0) return item.text.charCodeAt(item.text.length - 1) === 0x20;
  }
  return false;
}

/** The character before the run of U+0020 spaces that ends at `point`
 * (the base of its cluster), through any number of text items; undefined
 * at the line start or a non-text item. Reads the space run once. */
function characterBeforeSpaces(line: readonly LineItem[], point: LinePoint): number | undefined {
  let index = point.index;
  let offset = point.offset;
  for (;;) {
    if (offset === 0) {
      index -= 1;
      const item = line[index];
      if (!isText(item)) return undefined;
      offset = item.text.length;
      continue;
    }
    if ((line[index] as LayoutTextSeg).text.charCodeAt(offset - 1) !== 0x20) {
      return codePointEndingAt(line, { index, offset });
    }
    offset -= 1;
  }
}

/** WORD_KINSOKU_TABLES: the line may not end at `point`, a break after a
 * run of U+0020 spaces, when the character after the spaces may not begin a
 * line or the character before them may not end one. */
function spacedBreakForbidden(
  line: readonly LineItem[],
  point: LinePoint,
  next: string,
  spaced: SpacedKinsokuEdges,
): boolean {
  if (!spaceBefore(line, point)) return false;
  const lead = codePointLeadingAt(line, point, next);
  if (lead !== undefined && spaced.start.has(lead)) return true;
  const before = characterBeforeSpaces(line, point);
  return before !== undefined && spaced.end.has(before);
}

/** The per-character table at a boundary beside a CJK character, no space
 * between: a mark of another script (¢, ◽) that leads its own segment
 * after kana may not begin the line either (WORD_KINSOKU_TABLES). */
function cjkSeamLeadForbidden(
  line: readonly LineItem[],
  point: LinePoint,
  next: string,
  kinsoku: KinsokuRules,
): boolean {
  const lead = codePointLeadingAt(line, point, next);
  if (lead === undefined || !kinsoku.lineStartForbidden.has(lead) || spaceBefore(line, point)) return false;
  const end = codePointEndingAt(line, point);
  return isCjkBreakChar(lead) || (end !== undefined && isCjkBreakChar(end));
}

/** UAX #14 LB13: ASCII closing punctuation (CL, CP), exclamation (EX) and
 * infix separators (IS) that no break may precede, in any script. */
const UAX14_LB13_ASCII_NON_STARTERS: ReadonlySet<number> = new Set([...'!),.:;?]}'].map((ch) => ch.codePointAt(0)!));

/** Whether a source seam before `lead`, with no space between, is no line
 * break: UAX #14 LB13 for the ASCII marks whatever kinsoku says, and the
 * per-character kinsoku table (WORD_KINSOKU_TABLES), as inside one run. */
export function seamLeadForbidden(lead: number, kinsoku: Pick<KinsokuRules, 'lineStartForbidden'>): boolean {
  return UAX14_LB13_ASCII_NON_STARTERS.has(lead) || kinsoku.lineStartForbidden.has(lead);
}

/** Whether a text item's own boundary at `offset` is one the line breaker
 * breaks at: a SEA dictionary or script break, any grapheme boundary of
 * CJK text (the per-character path), an authored hyphen or URL break of
 * other text, never a protected no-break edge. Decided once per item. */
const itemOpportunities = new WeakMap<LayoutTextSeg, (offset: number) => boolean>();

function windowHolds(window: TextBreakWindow | undefined, offset: number): boolean {
  if (!window) return false;
  let low = window.start;
  let high = window.end;
  const target = offset + window.origin;
  while (low < high) {
    const middle = (low + high) >>> 1;
    if (window.offsets[middle]! < target) low = middle + 1;
    else high = middle;
  }
  return low < window.end && window.offsets[low] === target;
}

function itemBreaksAt(item: LayoutTextSeg, offset: number): boolean {
  let breaksAt = itemOpportunities.get(item);
  if (!breaksAt) {
    const protectedOffsets = protectedNoBreakOffsets(item);
    const sea = item.seaBreaks ? new Set(item.seaBreaks) : undefined;
    const cjk = sea === undefined && hasCJKBreakOpportunity(item.text);
    const explicit = item.explicitBreaks;
    breaksAt = (at) => !protectedOffsets.has(at)
      && (sea ? sea.has(at) : cjk || windowHolds(explicit, at));
    itemOpportunities.set(item, breaksAt);
  }
  return breaksAt(offset);
}

/** `point` is a break opportunity of the line: a source seam the segments
 * mark breakable (no joinPrev or hard join before the item), or an
 * opportunity inside a text item (itemBreaksAt). */
function breakOpportunity(line: readonly LineItem[], point: LinePoint): boolean {
  const item = line[point.index];
  if (!isText(item)) return true;
  if (point.offset > 0) return itemBreaksAt(item, point.offset);
  return item.joinPrev !== true && item.hardJoinPrev !== true;
}

/** Whether `rules` are per-language tables (WORD_KINSOKU_TABLES), which
 * always carry the across-space sets, rather than the established rules a
 * paragraph falls back to (paragraph-measure.ts), which carry none. Every
 * rule the tables add applies under the former only. */
export function perLanguageTables(rules: Pick<KinsokuRules, 'spacedLineStartForbidden'>): boolean {
  return rules.spacedLineStartForbidden !== undefined;
}

/** §17.3.1.16 with WORD_KINSOKU_TABLES over the whole line: the last break
 * opportunity before the line end at which the line may end. At a break
 * after U+0020 spaces the spaced edges decide (spacedBreakForbidden);
 * elsewhere the per-character tables. A Latin word is never cut: only the
 * line's break opportunities are candidates (breakOpportunity). Undefined
 * when no such boundary leaves content on the line; that search is kept, as
 * the grapheme search keeps its own (`spacedKinsokuBlockedLength`). */
function opportunityRetractionPoint(
  breakerState: BreakerState,
  kinsoku: KinsokuRules,
  spaced: SpacedKinsokuEdges,
  next: string,
): LinePoint | undefined {
  const line = breakerState.currentLine;
  for (let point = previousPoint(line, { index: line.length, offset: 0 });
    point && point.index >= breakerState.spacedKinsokuBlockedLength; point = previousPoint(line, point)) {
    const lead = codePointLeadingAt(line, point, next);
    if (lead === undefined || WHITESPACE_RE.test(String.fromCodePoint(lead))) continue;
    if (!breakOpportunity(line, point) || splitsCluster(line, point, lead)) continue;
    if (spaceBefore(line, point)) {
      if (spacedBreakForbidden(line, point, next, spaced)) continue;
    } else {
      if (kinsoku.lineStartForbidden.has(lead)) continue;
      const end = codePointEndingAt(line, point);
      if (end !== undefined && kinsoku.lineEndForbidden.has(end)) continue;
    }
    if (point.offset === 0 && !contentBefore(line, point.index)) break;
    return point;
  }
  breakerState.spacedKinsokuBlockedLength = line.length;
  return undefined;
}

/** §17.3.1.16 over the whole line: the last boundary of the line, at or
 * before its end (`mustMove`: strictly before it, the unit after the line
 * being line-start-forbidden), that leaves no line-end-forbidden character
 * ending the line and no line-start-forbidden character or space leading
 * the next. Units are crossed whole, through any number of segments: the
 * rule is about characters, so a run seam does not end the search,
 * consecutive openers of different runs move together, and a ruby cell is
 * never cut. 'blocked': no such boundary leaves content on the line.
 *
 * With `spaced` (WORD_KINSOKU_TABLES) the line end is also illegal at a
 * forbidden space break or before a forbidden mark of its own segment
 * beside a CJK character. Where the line ends after U+0020 spaces, the
 * break opportunities are searched first (opportunityRetractionPoint) for a
 * point `accepts` takes; when they offer none, or the line ends elsewhere,
 * the result is the one without `spaced`: the line ends where it does, or at
 * the grapheme search's point. Where no opportunity after spaces can move,
 * the established table decides that boundary alone (no Latin word is cut
 * for a member only the Word tables name). Where the Word tables leave no point at all,
 * the established table searches the line again (establishedKinsoku), so a
 * table member never keeps the line past its end where that table would not.
 *
 * A boundary inside the line is legal or not whatever follows the line, so
 * a search that found none need not be repeated: the line's length at that
 * search is kept (`kinsokuBlockedLength`), and a later search over the
 * longer line stops there. A line of forbidden characters that grows one
 * overflowing character at a time is therefore searched in linear work. */
function lineRetractionPoint(
  breakerState: BreakerState,
  kinsoku: KinsokuRules,
  spaced: SpacedKinsokuEdges | undefined,
  next: string,
  mustMove: boolean,
  accepts: (point: LinePoint) => boolean = () => true,
): RetractionPoint {
  if (!perLanguageTables(kinsoku)) return establishedLineRetractionPoint(breakerState, kinsoku, next, mustMove);
  const line = breakerState.currentLine;
  let point: LinePoint | undefined = { index: line.length, offset: 0 };
  // At a break after U+0020 spaces only the spaced tables decide: the
  // per-character table does not apply across a space (a paragraph with
  // kinsoku off has empty spaced tables and breaks there).
  if (mustMove && spaced && spaceBefore(line, point) && !spacedBreakForbidden(line, point, next, spaced)) return 'none';
  // The line may end where it does unless that leaves a line-end-forbidden
  // character there or cuts a grapheme cluster (the text after the line
  // opens with a mark of the line's last character).
  let endLegal = false;
  if (!mustMove) {
    const end = codePointEndingAt(line, point);
    endLegal = (end === undefined || !kinsoku.lineEndForbidden.has(end))
      && !splitsCluster(line, point, codePointLeadingAt(line, point, next));
    if (endLegal && !(spaced && (spacedBreakForbidden(line, point, next, spaced)
      || cjkSeamLeadForbidden(line, point, next, kinsoku)))) return 'none';
  }
  if (spaced && spaceBefore(line, point)) {
    const opportunity = opportunityRetractionPoint(breakerState, kinsoku, spaced, next);
    if (opportunity && accepts(opportunity)) return opportunity;
    if (endLegal) return 'none';
    // No break opportunity can move: the spaced rule is dropped for this
    // boundary and the established table decides it, as before the Word
    // tables. A leader it allows begins the next line after the space, and
    // the Latin word before the spaces is not cut for WORD_KINSOKU_TABLES.
    // (A mark that opens `next` and joins the space keeps the cluster rule.)
    const leader = codePointLeadingAt(line, point, next);
    if (!splitsCluster(line, point, leader)) {
      if (leader === undefined || !establishedKinsoku(kinsoku).lineStartForbidden.has(leader)) return 'none';
      return establishedRetractionPoint(breakerState, kinsoku, next, mustMove);
    }
  }
  if (mustMove) point = previousPoint(line, point);
  const found = graphemeRetractionPoint(line, point, next, kinsoku, breakerState.kinsokuBlockedLength);
  if (typeof found === 'object') {
    if (!spaced || breakOpportunity(line, found)) return found;
    // A point inside a word (no break opportunity there): the word-keeping
    // search decides instead, so an earlier U+0020 or CJK opportunity takes
    // the word down whole; where none moves, the established table decides.
    const opportunity = opportunityRetractionPoint(breakerState, kinsoku, spaced, next);
    if (opportunity && accepts(opportunity)) return opportunity;
    return establishedRetractionPoint(breakerState, kinsoku, next, mustMove);
  }
  // Only a search that found no legal point at all is kept: a protected
  // edge blocks for what follows it now.
  if (found === undefined) breakerState.kinsokuBlockedLength = line.length;
  // WORD_KINSOKU_TABLES: where the tables leave no legal point, the
  // established table decides, as it did before them (establishedKinsoku).
  return establishedRetractionPoint(breakerState, kinsoku, next, mustMove);
}

/** lineRetractionPoint under the established rules: the last boundary at
 * or before the line end (`mustMove`: strictly before it) that leaves no
 * line-end-forbidden character ending the line, no line-start-forbidden
 * character or space leading the next and no grapheme cluster cut. */
function establishedLineRetractionPoint(
  breakerState: BreakerState,
  kinsoku: KinsokuRules,
  next: string,
  mustMove: boolean,
): RetractionPoint {
  const line = breakerState.currentLine;
  let point: LinePoint | undefined = { index: line.length, offset: 0 };
  if (mustMove) point = previousPoint(line, point);
  else {
    const end = codePointEndingAt(line, point);
    if ((end === undefined || !kinsoku.lineEndForbidden.has(end))
      && !splitsCluster(line, point, codePointLeadingAt(line, point, next))) return 'none';
  }
  for (; point && point.index >= breakerState.kinsokuBlockedLength; point = previousPoint(line, point)) {
    const lead = codePointLeadingAt(line, point, next);
    const end = codePointEndingAt(line, point);
    if (splitsCluster(line, point, lead)) continue;
    if (lead !== undefined
      && (WHITESPACE_RE.test(String.fromCodePoint(lead)) || kinsoku.lineStartForbidden.has(lead))) continue;
    if (end !== undefined && kinsoku.lineEndForbidden.has(end)) continue;
    if (point.offset === 0 && !contentBefore(line, point.index)) break;
    return point;
  }
  breakerState.kinsokuBlockedLength = line.length;
  return 'blocked';
}

/** lineRetractionPoint by the established table (establishedKinsoku), the
 * placement the line had before WORD_KINSOKU_TABLES. */
function establishedRetractionPoint(
  breakerState: BreakerState,
  kinsoku: KinsokuRules,
  next: string,
  mustMove: boolean,
): RetractionPoint {
  const line = breakerState.currentLine;
  const established = establishedKinsoku(kinsoku);
  if (established === kinsoku) return 'blocked';
  const start = mustMove ? previousPoint(line, { index: line.length, offset: 0 }) : { index: line.length, offset: 0 };
  const fallback = graphemeRetractionPoint(line, start, next, established, breakerState.establishedKinsokuBlockedLength);
  // The established table may let the line end where it does.
  if (typeof fallback === 'object') return fallback.index === line.length ? 'none' : fallback;
  if (fallback === undefined) breakerState.establishedKinsokuBlockedLength = line.length;
  return 'blocked';
}

/** The last boundary from `point` back to `floor` at which `rules` let the
 * line end, crossing grapheme clusters and indivisible units, never a space
 * leading the next line; undefined when none leaves content on the line,
 * 'protected' when a protected edge is the only one left. */
function graphemeRetractionPoint(
  line: readonly LineItem[],
  point: LinePoint | undefined,
  next: string,
  rules: KinsokuRules,
  floor: number,
): LinePoint | 'protected' | undefined {
  // A hard source seam or a protected no-break edge is no boundary the line
  // can end at (retractLineFrom): the search goes on before the glued group
  // to the group's own break opportunity. Where none is left, the line ends
  // at the group's last legal boundary inside a word (an overlong word's
  // cut) rather than running the line past its end; 'protected' when only
  // protected edges were legal.
  let glued = false;
  let insideGlued: LinePoint | undefined;
  let protectedLegal = false;
  for (; point && point.index >= floor; point = previousPoint(line, point)) {
    const isProtected = point.index < line.length && protectedBoundary(line, point);
    if (isProtected) glued = true;
    const lead = codePointLeadingAt(line, point, next);
    const end = codePointEndingAt(line, point);
    if (splitsCluster(line, point, lead)) continue;
    if (lead !== undefined
      && (WHITESPACE_RE.test(String.fromCodePoint(lead)) || rules.lineStartForbidden.has(lead))) continue;
    if (end !== undefined && rules.lineEndForbidden.has(end)) continue;
    if (point.offset === 0 && !contentBefore(line, point.index)) break;
    if (isProtected) {
      protectedLegal = true;
      continue;
    }
    if (glued && !breakOpportunity(line, point)) {
      insideGlued ??= point;
      continue;
    }
    return point;
  }
  return insideGlued ?? (protectedLegal ? 'protected' : undefined);
}

const establishedViews = new WeakMap<KinsokuRules, KinsokuRules>();

/** WORD_KINSOKU_TABLES: the rules a placement falls back to where the Word
 * tables leave no legal one. A character is forbidden only where both the
 * Word table and the established JIS X 4051 table (DEFAULT_KINSOKU_RULES,
 * which decided every break before the Word tables) forbid it, and no table
 * applies across spaces: wherever the established table finds a point, so
 * do these, and where these keep a character past the line end, the
 * established table kept it too. */
export function establishedKinsoku(rules: KinsokuRules): KinsokuRules {
  let view = establishedViews.get(rules);
  if (!view) {
    // Rules without the across-space sets are no Word table (a caller's
    // own table): they are what decides, the fallback included.
    view = rules.spacedLineStartForbidden === undefined && rules.spacedLineEndForbidden === undefined
      ? rules
      : Object.freeze({
        enabled: rules.enabled,
        lineStartForbidden: intersection(rules.lineStartForbidden, DEFAULT_KINSOKU_RULES.lineStartForbidden),
        lineEndForbidden: intersection(rules.lineEndForbidden, DEFAULT_KINSOKU_RULES.lineEndForbidden),
      });
    establishedViews.set(rules, view);
  }
  return view;
}

function intersection(left: ReadonlySet<number>, right: ReadonlySet<number>): ReadonlySet<number> {
  const out = new Set<number>();
  for (const member of left) if (right.has(member)) out.add(member);
  return out;
}

/** `next` is glued (joinPrev) to the line's end through a member that only
 * WORD_KINSOKU_TABLES glue (a mark of the table that DEFAULT_KINSOKU_RULES
 * lets begin a line): the unit then moves with the line's end, as a
 * forbidden leader does, rather than `next` being cut as an overlong unit. */
function gluedByTablesOnly(line: readonly LineItem[], next: LayoutTextSeg, kinsoku: KinsokuRules): boolean {
  if (next.joinPrev !== true || next.hardJoinPrev === true) return false;
  for (let index = line.length - 1; index >= 0; index -= 1) {
    const item = line[index];
    if (!isText(item) || item.joinPrev !== true || item.hardJoinPrev === true) return false;
    const lead = item.text.codePointAt(0);
    if (lead !== undefined && kinsoku.lineStartForbidden.has(lead) && !DEFAULT_KINSOKU_RULES.lineStartForbidden.has(lead)) return true;
  }
  return false;
}

/** The queued text after a leader was, before WORD_KINSOKU_TABLES, glued to
 * it up to a hard seam: each segment is glued (joinPrev) or opens with a
 * DEFAULT_KINSOKU_RULES line-start-forbidden character, until a hard-joined
 * one (hardJoinPrev). */
function leadsFormerlyGluedUnit(queue: Iterable<unknown>): boolean {
  for (const item of queue) {
    if (!isText(item as LineItem)) return false;
    const segment = item as LayoutTextSeg;
    if (segment.hardJoinPrev === true) return true;
    const lead = segment.text.codePointAt(0);
    if (segment.joinPrev !== true && (lead === undefined || !DEFAULT_KINSOKU_RULES.lineStartForbidden.has(lead))) return false;
  }
  return false;
}

/** A segment as it leads, or follows on, the next line after a retraction. */
function requeued(
  context: KinsokuLine,
  item: LayoutTextSeg,
  start: number,
  leadsLine: boolean,
): LayoutTextSeg {
  // A placed unit's members keep their identity: they are their unit's
  // members and their cell's pieces.
  if (placedUnitOf(item)) return item;
  const text = item.text.slice(start);
  const slice: LayoutTextSeg = {
    ...item,
    ...RESET_SLICED_TEXT_MEASUREMENT,
    text,
    ...slicedTextMetadata(item, start, item.text.length),
  };
  return {
    ...slice,
    measuredWidth: context.strAdvance(slice, text, true),
    // The retraction creates a real line boundary. The old source seam was
    // either retained in the head or was soft; it must not be projected
    // onto this newly-created suffix.
    ...(leadsLine ? { joinPrev: undefined, hardJoinPrev: undefined } : {}),
    src: advanceLineBoundary(item.src!, start),
    seaBreaks: rebaseSeaBreaks(item.seaBreaks, start),
  };
}

/** The advance of the line from `point` on, as it would lead the next line. */
function retractedAdvance(context: KinsokuLine, point: LinePoint): number {
  const line = context.breakerState.currentLine;
  let total = 0;
  for (let index = point.index; index < line.length; index += 1) {
    const item = line[index] as LayoutTextSeg;
    total += index === point.index && point.offset > 0
      ? requeued(context, item, point.offset, true).measuredWidth
      : item.measuredWidth;
  }
  return total;
}

/** End the current line at `point`: everything after it is taken back, in
 * any number of items, and returned to be queued. The line returns to its
 * state before the first retracted item was admitted (line-admission.ts);
 * an item cut by the point has its head admitted again, so the line's
 * extents, grid allocation and gaps are those of the content it keeps.
 * Blocked without cutting when the point is a protected source seam. */
/** Moving a whole segment would cut the hard source seam immediately
 * before it. A protected no-break edge is equally indivisible. */
function protectedBoundary(line: readonly LineItem[], point: LinePoint): boolean {
  const cut = line[point.index];
  if (!isText(cut)) return false;
  if (point.offset === 0) return cut.hardJoinPrev === true;
  // protectedNoBreakOffsets, without building its set per boundary.
  return cut.noBreakRanges?.some((range) => range.start === point.offset || range.end === point.offset) === true;
}

function retractLineFrom(context: KinsokuLine, point: LinePoint): CrossRunKinsokuRetraction {
  const { breakerState } = context;
  const line = breakerState.currentLine;
  const cut = line[point.index] as LayoutTextSeg;
  if (protectedBoundary(line, point)) return { kind: 'blocked' };
  context.materializeLatinSpaceCompression();
  const admission = breakerState.admissions[point.index]!;
  const taken = retractLineItems(breakerState, point.index) as LayoutTextSeg[];
  const moved = taken.map((item, index) => requeued(context, item, index === 0 ? point.offset : 0, index === 0));
  if (point.offset > 0) {
    // The head keeps its first glyph and predecessor, so it keeps the
    // incoming WORD_KERNED_SPACE_PAIRS seam pair (bounded by its own advance).
    // It is admitted by its natural width: the admission allocates it on
    // the character grid, in the script block it joins.
    const headText = cut.text.slice(0, point.offset);
    const headNaturalW = context.strNaturalAdvance(cut, headText);
    const seamPair = Math.max(cut.leadingWordBoundaryPx ?? 0, -headNaturalW);
    const headW = headNaturalW + seamPair;
    context.addToLine({
      ...cut,
      ...RESET_SLICED_TEXT_MEASUREMENT,
      text: headText,
      measuredWidth: headW,
      ...(seamPair === 0 ? {} : { leadingWordBoundaryPx: seamPair }),
      ...slicedTextMetadata(cut, 0, point.offset),
    }, headW, admission.h, admission.asc, admission.desc);
    breakerState.latinLineHomogeneous = false;
  }
  return { kind: 'retracted', tail: moved[0]!, followers: moved.slice(1) };
}

function retractAt(context: KinsokuLine, point: RetractionPoint): CrossRunKinsokuRetraction {
  return typeof point === 'string' ? { kind: point } : retractLineFrom(context, point);
}

/** A unit wider than its line breaks between graphemes, never at a
 * protected edge (an authored noBreakHyphen range, a glue character:
 * WORD_GLUE_CHARACTER_NO_BREAK) nor at a hard source seam. The text that
 * leads the next line is hard-joined to the line's end and no grapheme of
 * it fits, so the line ends at its last grapheme boundary that is neither,
 * keeping content on the line; the text after it moves down. 'blocked' when
 * there is none. Only the protected stretch before the line's end is read. */
export function retractToUnprotectedBoundary(context: KinsokuLine): CrossRunKinsokuRetraction {
  const point = unprotectedBoundary(context.breakerState.currentLine, context.kinsoku)
    // WORD_KINSOKU_TABLES: where the tables leave none, the established
    // table decides, as it did before them (establishedKinsoku).
    ?? (establishedKinsoku(context.kinsoku) === context.kinsoku
      ? undefined : unprotectedBoundary(context.breakerState.currentLine, establishedKinsoku(context.kinsoku)));
  return point ? retractLineFrom(context, point) : { kind: 'blocked' };
}

function unprotectedBoundary(line: readonly LineItem[], kinsoku: KinsokuRules): LinePoint | undefined {
  let protectedIndex = -1;
  let protectedOffsets: ReadonlySet<number> = new Set();
  for (let point = previousPoint(line, { index: line.length, offset: 0 }); point; point = previousPoint(line, point)) {
    const cut = line[point.index];
    if (!isText(cut) || placedUnitOf(cut)) break;
    if (point.offset === 0) {
      if (!contentBefore(line, point.index)) break;
      // An empty item (an unselected optional hyphen marker) adds no
      // boundary: the seam is the next text's, or the hard one ending the line.
      let at = point.index;
      while (at < line.length && isText(line[at]) && (line[at] as LayoutTextSeg).text.length === 0) at += 1;
      if (at === line.length || isText(line[at]) && (line[at] as LayoutTextSeg).hardJoinPrev === true) continue;
    } else {
      if (protectedIndex !== point.index) {
        protectedIndex = point.index;
        protectedOffsets = protectedNoBreakOffsets(cut);
      }
      if (protectedOffsets.has(point.offset)) continue;
    }
    const lead = codePointLeadingAt(line, point, '');
    if (splitsCluster(line, point, lead)) continue;
    // §17.3.1.16: the emergency boundary leaves no line-end-forbidden
    // character ending the line and no line-start-forbidden one leading the
    // next.
    const end = codePointEndingAt(line, point);
    if (kinsoku.enabled && (end !== undefined && kinsoku.lineEndForbidden.has(end)
      || lead !== undefined && kinsoku.lineStartForbidden.has(lead))) continue;
    return point;
  }
  return undefined;
}

/** §17.3.1.16: `next`, which does not fit the current line, would lead the
 * next line with a line-start-forbidden character. The end of the current
 * line moves down to lead it instead (cross-run 追い出し). 'blocked' when
 * nothing can move and the established table forbids the leader too: the
 * caller keeps the leader on the current line. */
export function retractLeadingKinsoku(
  context: KinsokuLine,
  next: LayoutTextSeg,
  /** `next` is a glued member that would otherwise be cut as an overlong
   * unit: it moves with the line's end only to a break opportunity that keeps
   * words whole, and also when not led by a forbidden character where its
   * unit would fit a line (`unitFits`) or a mark only WORD_KINSOKU_TABLES
   * glue joins it to the line's end. */
  gluedMember?: { readonly unitFits: boolean },
  /** Whether the text moved down, `retractedAdvancePx` wide, fits a whole
   * line beside the unit `next` leads (as retractLineEndForbidden's
   * `admits`): a word moves down with the leader across spaces only then. */
  admits: (retractedAdvancePx: number) => boolean = () => true,
): CrossRunKinsokuRetraction {
  const { kinsoku } = context;
  const line = context.breakerState.currentLine;
  const firstCp = next.text.codePointAt(0);
  const last = line.at(-1);
  if (firstCp === undefined || !isText(last)
    || !kinsoku.lineStartForbidden.has(firstCp)
      && !(gluedMember && kinsoku.enabled && context.spaced !== undefined
        && (gluedMember.unitFits && next.joinPrev === true && next.hardJoinPrev !== true
          || gluedByTablesOnly(line, next, kinsoku)))) {
    return { kind: 'none' };
  }
  const point = kinsoku.enabled
    ? lineRetractionPoint(context.breakerState, kinsoku, context.spaced, next.text, true,
      (point) => admits(retractedAdvance(context, point))) : 'none';
  if (gluedMember && (typeof point === 'string' || !breakOpportunity(line, point))) return { kind: 'none' };
  // A leader only the Word tables forbid, kept from nothing that can move,
  // begins the line as it did before them (establishedKinsoku).
  if (point === 'blocked' && !establishedKinsoku(kinsoku).lineStartForbidden.has(firstCp)) return { kind: 'none' };
  // A leader both tables forbid after U+0020 spaces with no word to move,
  // which leads a unit hard-joined by glue (WORD_GLUE_CHARACTER_NO_BREAK)
  // through marks DEFAULT_KINSOKU_RULES glued and WORD_KINSOKU_TABLES leave
  // unglued: the last space moves down with it, as that unit's emergency
  // boundary did before the tables (retractToUnprotectedBoundary), rather
  // than the leader being forced past the band.
  if (point === 'blocked' && wordTablesApply(context.spaced) && leadsFormerlyGluedUnit(context.breakerState.queue)) {
    const end = { index: line.length, offset: 0 };
    const space = previousPoint(line, end);
    if (space && spaceBefore(line, end) && (space.offset > 0 || contentBefore(line, space.index))
      && WHITESPACE_RE.test(String.fromCodePoint(codePointLeadingAt(line, space, next.text) ?? 0x61))) {
      return retractAt(context, space);
    }
  }
  return retractAt(context, point);
}

/** §17.3.1.16: a line must not end with a line-end-forbidden character (an
 * opening bracket), and UAX #29: nor inside a grapheme cluster. When `next`
 * moves to the next line, the line's forbidden end (every consecutive
 * opener, whichever runs they are of, a ruby cell ending in one, or the
 * character whose mark opens `next`) moves with it, provided `admits` the
 * moved advance beside the unit `next` leads on a line; otherwise it cannot
 * be kept from a line edge and stays. WORD_KINSOKU_TABLES (`spaced`): nor at
 * spaces after a line-end-forbidden character or before a
 * line-start-forbidden one; the word before them moves with the mark when
 * `admits` it, and otherwise the line ends at the spaces. */
export function retractLineEndForbidden(
  context: KinsokuLine,
  next: LayoutTextSeg,
  admits: (retractedAdvancePx: number) => boolean,
): CrossRunKinsokuRetraction {
  const { kinsoku } = context;
  const line = context.breakerState.currentLine;
  const end = { index: line.length, offset: 0 };
  // A mark is never parted from its base, whatever fits and whether or not
  // kinsoku applies; an opener stays when the move does not fit.
  const cutsCluster = splitsCluster(line, end, codePointLeadingAt(line, end, next.text));
  if (!kinsoku.enabled && !cutsCluster) return { kind: 'none' };
  const admitted = (point: LinePoint) => cutsCluster || admits(retractedAdvance(context, point));
  const point = lineRetractionPoint(context.breakerState, kinsoku, context.spaced, next.text, false, admitted);
  if (typeof point === 'string') return { kind: 'none' };
  if (!admitted(point)) return { kind: 'none' };
  const retraction = retractLineFrom(context, point);
  return retraction.kind === 'retracted' ? retraction : { kind: 'none' };
}


/** Keep a forbidden leader with its owner when retraction is blocked. */
export function keepLeadingKinsoku(
  breakerState: ReturnType<typeof createLineBreakerState>,
  strNaturalAdvance: (segment: LayoutTextSeg, text: string) => number,
  addToLine: (
    segment: LayoutTextSeg | LayoutImageSeg | LayoutMathSeg | LayoutTabSeg,
    width: number,
    height: number,
    ascent: number,
    descent: number,
  ) => void,
  queueEmergencyTail: (segment: LayoutTextSeg, split: number) => void,
  segment: LayoutTextSeg,
  h: number,
  asc: number,
  desc: number,
): boolean {
  const firstEnd = graphemeClusterOffsets(segment.text)[0] ?? segment.text.length;
  if (firstEnd <= 0) return false;
  const prefix = segment.text.slice(0, firstEnd);
  const prefixWidth = strNaturalAdvance(segment, prefix);
  addToLine(
    {
      ...segment,
      ...RESET_SLICED_TEXT_MEASUREMENT,
      text: prefix,
      measuredWidth: prefixWidth,
      ...slicedTextMetadata(segment, 0, firstEnd),
    },
    prefixWidth,
    h,
    asc,
    desc,
  );
  if (firstEnd < segment.text.length) queueEmergencyTail(segment, firstEnd);
  return true;
}
