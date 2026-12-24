import { advanceLineBoundary } from './source-cursor.js';
import { retractLineItems } from './line-admission.js';
import { isWordLineBreakDash } from '../layout/line-compatibility.js';
import { placedUnitOf } from './ruby-cell.js';
import type { KinsokuRules } from '@silurus/ooxml-core';
import { DEFAULT_KINSOKU_RULES, graphemeClusterOffsets, isCjkBreakChar, lineBreakClass } from '@silurus/ooxml-core';
import type { TextBreakWindow } from './text-break-window.js';
import { type LayoutImageSeg, type LayoutMathSeg, type LayoutSeg, type LayoutTabSeg, type LayoutTextSeg } from './model.js';
import { gluedMemberMayRetract, isInklessLineItem, type createLineBreakerState } from './break-queue.js';
import { RESET_SLICED_TEXT_MEASUREMENT, protectedNoBreakOffsets, slicedTextMetadata } from './advance.js';
import { breaksBetweenCharacters, rebaseSeaBreaks } from './text-runs.js';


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
  /** Shrinks the line's Latin spaces by what `next`, `nextFitWidth` wide,
   * needs to fit (performFitLatinSpaces). */
  readonly fitLatinSpaces: (next: LayoutTextSeg, nextFitWidth: number) => boolean;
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
  /** The advance of `leader`, the items of `line` from `from` on and then
   * `unit` as the start of a line (performLineStartAdvance); `following` is
   * what follows `leader`. */
  readonly lineStartAdvance: (
    leader: LayoutSeg, line: readonly LayoutSeg[], from: number, unit: FollowingUnit, following: Iterable<LayoutSeg>,
  ) => number;
}

/** A piece of the unit that follows moved text, as the line builder places
 * it (performAddToLine): text of a segment, measured as it would be
 * placed, or a whole item with the natural width its placement is given (a
 * ruby cell's pieces, a fixed fitText region). */
export type LineStartPiece =
  | Readonly<{ segment: LayoutTextSeg; text: string }>
  | Readonly<{ segment: LayoutSeg; naturalPx: number }>;

/** The unit that follows text a retraction moves down, `width` wide as its
 * caller fits it. Its `text` (the pieces, read on demand, and the width its
 * caller measured them before that fit) is measured on the line it starts
 * after the moved text (a character grid allocates them in the same
 * blocks), and what the fit adds to or takes from that measure (spaces it
 * charges or leaves hanging) applies after them. */
export interface FollowingUnit {
  readonly width: number;
  readonly text: () => UnitText;
}

/** The pieces of a {@link FollowingUnit}. */
export interface UnitText {
  readonly pieces: readonly LineStartPiece[];
  readonly width: number;
}

/** The advance of the text a retraction moves down followed by a unit, as
 * the line it would start. */
export type MovedAdvance = (unit: FollowingUnit) => number;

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

/** The base code point of the grapheme cluster that ends `text`: the
 * character its combining marks, variation selector or joiner sequence
 * extend, which is the one the kinsoku tables classify. */
function clusterBaseEnding(text: string): number | undefined {
  if (text.length === 0) return undefined;
  return text.codePointAt(graphemeClusterOffsets(text).filter((bound) => bound < text.length).at(-1) ?? 0);
}

/** The character that would end the line broken at `point`: the base code
 * point of the last cluster before it, read inside the item that holds it
 * (the established rules' reading, kept as it is: the paragraph fallback
 * lays out as they always did). */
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

/** WORD_KINSOKU_TABLES: codePointEndingAt, also where the cluster's marks
 * are items of their own (a combining mark or a variation selector in a
 * run of other formatting): the tables name the base, wherever the runs
 * are cut. Every check of the tables reads the line's end by it. */
function clusterBaseEndingAt(line: readonly LineItem[], point: LinePoint): number | undefined {
  let index = point.index;
  let offset = point.offset;
  while (offset === 0) {
    index -= 1;
    const item = line[index];
    if (!isText(item)) return undefined;
    offset = item.text.length;
  }
  const item = line[index] as LayoutTextSeg;
  const start = clusterStartBefore(item, offset);
  const base = item.text.codePointAt(start)!;
  // A cluster that opens its item may go on from the items before it; no
  // character below U+0300 extends one (splitsCluster).
  if (start > 0 || base < 0x300) return base;
  const before = textBefore(line, index);
  const cluster = item.text.slice(0, offset);
  return continuationOf(before, cluster) > 0 ? clusterBaseEnding(before + cluster) : base;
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
      return clusterBaseEndingAt(line, { index, offset });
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
  return edgesForbidBreak(characterBeforeSpaces(line, point), codePointLeadingAt(line, point, next), true, NO_TABLE, spaced);
}

const NO_TABLE: Pick<KinsokuRules, 'lineStartForbidden' | 'lineEndForbidden'> = {
  lineStartForbidden: NO_CODE_POINTS, lineEndForbidden: NO_CODE_POINTS,
};

/** §17.3.1.16 with WORD_KINSOKU_TABLES: whether a line may not end at a
 * boundary with `end` the character before it (before the run of U+0020
 * spaces that ends there, `acrossSpaces`) and `lead` the one leading the
 * next line. Across spaces the spaced edges decide where the pass enforces
 * them (`spaced`), the per-character table not applying across a space;
 * elsewhere the per-character tables. Every search for a boundary of a line
 * or of a segment's head decides by it (lineBreakForbidden,
 * textBreakForbidden). */
function edgesForbidBreak(
  end: number | undefined,
  lead: number | undefined,
  acrossSpaces: boolean,
  kinsoku: Pick<KinsokuRules, 'lineStartForbidden' | 'lineEndForbidden'>,
  spaced: SpacedKinsokuEdges | undefined,
): boolean {
  if (acrossSpaces && spaced) {
    return (lead !== undefined && spaced.start.has(lead)) || (end !== undefined && spaced.end.has(end));
  }
  return (lead !== undefined && kinsoku.lineStartForbidden.has(lead))
    || (!acrossSpaces && end !== undefined && kinsoku.lineEndForbidden.has(end));
}

/** The established rules' check of a boundary between `end` and `lead`,
 * spaces or not. */
function establishedBreakForbidden(end: number | undefined, lead: number | undefined, kinsoku: KinsokuRules): boolean {
  return (end !== undefined && kinsoku.lineEndForbidden.has(end)) || (lead !== undefined && kinsoku.lineStartForbidden.has(lead));
}

/** edgesForbidBreak at `point` of the line. */
function lineBreakForbidden(
  line: readonly LineItem[],
  point: LinePoint,
  next: string,
  kinsoku: KinsokuRules,
  spaced: SpacedKinsokuEdges | undefined,
  lead: number | undefined = codePointLeadingAt(line, point, next),
): boolean {
  const acrossSpaces = spaceBefore(line, point);
  const end = !acrossSpaces ? clusterBaseEndingAt(line, point)
    : spaced ? characterBeforeSpaces(line, point) : undefined;
  return edgesForbidBreak(end, lead, acrossSpaces, kinsoku, spaced);
}

/** edgesForbidBreak after `head`, the text of a segment that ends the line,
 * before `lead`; spaces that are all of `head` leave the character before
 * them to the line's own searches. */
export function textBreakForbidden(
  head: string,
  lead: number | undefined,
  kinsoku: Pick<KinsokuRules, 'lineStartForbidden' | 'lineEndForbidden'>,
  spaced: SpacedKinsokuEdges | undefined,
): boolean {
  const ink = head.replace(/ +$/u, '');
  const acrossSpaces = ink.length < head.length;
  return edgesForbidBreak(clusterBaseEnding(ink), lead, acrossSpaces, kinsoku, spaced);
}

/** edgesForbidBreak at the end of `line`, a line as it closed, before
 * `lead`, the character leading the next: the check of a committed end
 * (pass-operations.ts kinsokuTablesForbiddenEnd) by the rule the searches
 * above decide by. Across spaces only the across-space sets decide, where
 * the pass enforces them; elsewhere a line breaks at every space. An end at
 * an item that is not text is none the tables decide. */
export function lineEndForbidden(
  line: readonly LineItem[],
  lead: number,
  kinsoku: KinsokuRules,
  spaced: SpacedKinsokuEdges | undefined,
): boolean {
  const point = { index: line.length, offset: 0 };
  if (!isText(line.at(-1)) || (spaced === undefined && spaceBefore(line, point))) return false;
  return lineBreakForbidden(line, point, '', kinsoku, spaced, lead);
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
  const end = clusterBaseEndingAt(line, point);
  return isCjkBreakChar(lead) || (end !== undefined && isCjkBreakChar(end));
}

/** A dash glued to the text before it (WORD_DASH_LINE_BREAKS): the seam is no
 * ordinary break, but a unit wider than its line is cut there. */
export function gluedDash(item: LayoutTextSeg): boolean {
  return item.joinPrev === true && item.hardJoinPrev !== true && isWordLineBreakDash(item.text.codePointAt(0) ?? -1);
}

/** Whether the per-character table keeps `lead` from beginning a line after
 * `line`: a CJK mark, or a mark that ends CJK text, itself or after other such
 * marks and dashes (WORD_DASH_LINE_BREAKS). A mark of a word of another script
 * or of WORD_KOREAN_WORD_BREAKS is not: a unit wider than its line is cut
 * before it as before any character (WORD_OVERLONG_TOKEN_EMERGENCY_BREAK). */
export function markOfCjkText(
  line: readonly LineItem[], lead: number, kinsoku: Pick<KinsokuRules, 'lineStartForbidden'>,
): boolean {
  if (!kinsoku.lineStartForbidden.has(lead)) return false;
  let base = lead;
  for (let point: LinePoint = { index: line.length, offset: 0 };
    kinsoku.lineStartForbidden.has(base) || isWordLineBreakDash(base);) {
    if (isCjkBreakChar(base)) return true;
    const before = clusterBaseEndingAt(line, point);
    const previous = previousPoint(line, point);
    if (before === undefined || previous === undefined
      || (line[previous.index] as LayoutTextSeg).wholeWord) return false;
    base = before;
    point = previous;
  }
  return isCjkBreakChar(base) || lineBreakClass(base) === 'ID';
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
    const cjk = sea === undefined && breaksBetweenCharacters(item);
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
    if (lineBreakForbidden(line, point, next, kinsoku, spaced, lead)) continue;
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
 * point `accepts` takes; when they offer none, the line breaks at the
 * spaces ('none'). Where the line ends elsewhere, the grapheme search
 * decides, and a point of it inside a word gives way to an earlier
 * opportunity `accepts` takes. A line these rules cannot make legal is left
 * to the paragraph's fallback to the established rules (paragraph-measure.ts),
 * which a line that overflows or cuts a Latin word triggers.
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
    const end = clusterBaseEndingAt(line, point);
    endLegal = (end === undefined || !kinsoku.lineEndForbidden.has(end))
      && !splitsCluster(line, point, codePointLeadingAt(line, point, next));
    if (endLegal && !(spaced && (spacedBreakForbidden(line, point, next, spaced)
      || cjkSeamLeadForbidden(line, point, next, kinsoku)))) return 'none';
  }
  if (spaced && spaceBefore(line, point)) {
    const opportunity = opportunityRetractionPoint(breakerState, kinsoku, spaced, next);
    if (opportunity && accepts(opportunity)) return opportunity;
    // No word can move with the mark (none can, or it would not fit a whole
    // line beside the unit after it): the line breaks at the spaces. A mark
    // that opens `next` and joins the space keeps the cluster rule.
    if (!splitsCluster(line, point, codePointLeadingAt(line, point, next))) return 'none';
  }
  if (mustMove) point = previousPoint(line, point);
  const found = graphemeRetractionPoint(line, point, next, kinsoku, breakerState.kinsokuBlockedLength, spaced);
  if (typeof found === 'object') {
    if (!spaced || breakOpportunity(line, found)) return found;
    // A point inside a word (no break opportunity there): the word-keeping
    // search decides instead, so an earlier U+0020 or CJK opportunity takes
    // the word down whole; where none moves, the point stands.
    const opportunity = opportunityRetractionPoint(breakerState, kinsoku, spaced, next);
    return opportunity && accepts(opportunity) ? opportunity : found;
  }
  // Only a search that found no legal point at all is kept: a protected
  // edge blocks for what follows it now.
  if (found === undefined) breakerState.kinsokuBlockedLength = line.length;
  return 'blocked';
}

/** lineRetractionPoint under the established rules: the last boundary at
 * or before the line end (`mustMove`: strictly before it) that leaves no
 * line-end-forbidden character ending the line, no line-start-forbidden
 * character (a glued dash excepted: gluedDash) or space leading the next and
 * no grapheme cluster cut. */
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
    const item = line[point.index];
    if (lead !== undefined && !(point.offset === 0 && isText(item) && gluedDash(item))
      && (WHITESPACE_RE.test(String.fromCodePoint(lead)) || kinsoku.lineStartForbidden.has(lead))) continue;
    if (end !== undefined && kinsoku.lineEndForbidden.has(end)) continue;
    if (point.offset === 0 && !contentBefore(line, point.index)) break;
    return point;
  }
  breakerState.kinsokuBlockedLength = line.length;
  return 'blocked';
}

/** The last boundary from `point` back to `floor` at which `rules` (and
 * `spaced`, after U+0020 spaces: lineBreakForbidden) let the line end,
 * crossing grapheme clusters and indivisible units, never a space leading
 * the next line; undefined when none leaves content on the line,
 * 'protected' when a protected edge is the only one left. */
function graphemeRetractionPoint(
  line: readonly LineItem[],
  point: LinePoint | undefined,
  next: string,
  rules: KinsokuRules,
  floor: number,
  spaced?: SpacedKinsokuEdges,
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
    if (splitsCluster(line, point, lead)) continue;
    if (lead !== undefined && WHITESPACE_RE.test(String.fromCodePoint(lead))) continue;
    if (lineBreakForbidden(line, point, next, rules, spaced, lead)) continue;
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
  // WORD_EAST_ASIAN_AUTO_SPACE: a segment that starts the line owes no gap
  // to the text it followed (under the tables; the established rules a
  // paragraph falls back to keep their own measure).
  if (leadsLine && slice.autoSpaceBeforePt !== undefined && perLanguageTables(context.kinsoku)) {
    slice.autoSpaceLeadingPx = 0;
  }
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

/** The advance of the line from `point` on followed by a unit, as it would
 * lead the next line: under the tables measured as the start of that line
 * (KinsokuLine.lineStartAdvance), its first item as the line's leader (no
 * automatic gap or kerning pair toward the text it leaves, less the half
 * cell a compressed opening mark gains the line) and a character grid's
 * blocks opened afresh. The established rules a paragraph falls back to
 * (paragraph-measure.ts) re-measure only an item the point cuts and add the
 * unit's own width. */
function retractedAdvance(context: KinsokuLine, point: LinePoint): MovedAdvance {
  const line = context.breakerState.currentLine;
  if (!perLanguageTables(context.kinsoku)) {
    let total = 0;
    for (let index = point.index; index < line.length; index += 1) {
      const item = line[index] as LayoutTextSeg;
      total += index === point.index && point.offset > 0
        ? requeued(context, item, point.offset, true).measuredWidth
        : item.measuredWidth;
    }
    return (unit) => total + unit.width;
  }
  let leader: LayoutSeg | undefined;
  return (unit) => {
    if (leader === undefined) {
      const first = line[point.index]!;
      leader = (isText(first) && first.text.length > 0 ? requeued(context, first, point.offset, true) : first) as LayoutSeg;
    }
    return context.lineStartAdvance(leader, line as readonly LayoutSeg[], point.index + 1, unit,
      followingItems(line, point.index + 1, context.breakerState.queue));
  };
}

/** {@link retractedAdvance} of the line from item `index` on. */
export function movedLineAdvance(context: KinsokuLine, index: number): MovedAdvance {
  return retractedAdvance(context, { index, offset: 0 });
}

function* followingItems(line: readonly LineItem[], from: number, queue: Iterable<LayoutSeg>): Iterable<LayoutSeg> {
  for (let index = from; index < line.length; index += 1) yield line[index]! as LayoutSeg;
  yield* queue;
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
    context.fitLatinSpaces(cut, headW);
    context.addToLine({
      ...cut,
      ...RESET_SLICED_TEXT_MEASUREMENT,
      text: headText,
      measuredWidth: headW,
      ...(seamPair === 0 ? {} : { leadingWordBoundaryPx: seamPair }),
      ...slicedTextMetadata(cut, 0, point.offset),
    }, headW, admission.h, admission.asc, admission.desc);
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
 * there is none. Only the protected stretch before the line's end is read,
 * and only once: a boundary inside the line stays what it is whatever
 * follows the line, so a search that found none is kept
 * (`unprotectedBlockedLength`) and a later one stops there. */
export function retractToUnprotectedBoundary(context: KinsokuLine): CrossRunKinsokuRetraction {
  const point = unprotectedBoundary(context.breakerState, context.kinsoku, context.spaced);
  return point ? retractLineFrom(context, point) : { kind: 'blocked' };
}

function unprotectedBoundary(
  breakerState: BreakerState,
  kinsoku: KinsokuRules,
  spaced: SpacedKinsokuEdges | undefined,
): LinePoint | undefined {
  const line = breakerState.currentLine;
  let protectedIndex = -1;
  let protectedOffsets: ReadonlySet<number> = new Set();
  for (let point = previousPoint(line, { index: line.length, offset: 0 });
    point && point.index >= breakerState.unprotectedBlockedLength; point = previousPoint(line, point)) {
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
    // next (lineBreakForbidden, across spaces too, under the tables).
    if (kinsoku.enabled && (perLanguageTables(kinsoku) ? lineBreakForbidden(line, point, '', kinsoku, spaced, lead)
      : establishedBreakForbidden(codePointEndingAt(line, point), lead, kinsoku))) continue;
    return point;
  }
  // The seam at an empty item that ends the line is the next text's: open.
  let blocked = line.length;
  while (blocked > 0 && isText(line[blocked - 1]) && (line[blocked - 1] as LayoutTextSeg).text === '') blocked -= 1;
  breakerState.unprotectedBlockedLength = blocked;
  return undefined;
}

/** §17.3.1.16: `next`, which does not fit the current line, would lead the
 * next line with a line-start-forbidden character. The end of the current
 * line moves down to lead it instead (cross-run 追い出し). 'blocked' when
 * nothing can move: the caller keeps the leader on the current line. */
export function retractLeadingKinsoku(
  context: KinsokuLine,
  next: LayoutTextSeg,
  /** `next` is a glued member that would otherwise be cut as an overlong
   * unit: it moves with the line's end only to a break opportunity that keeps
   * words whole, and also when not led by a forbidden character where its
   * unit would fit a line (`unitFits`, asked last: it measures the unit)
   * or a mark only WORD_KINSOKU_TABLES glue joins it to the line's end. */
  gluedMember?: { readonly unitFits: () => boolean },
  /** Whether the text moved down (`moved`, its advance with a unit after
   * it) fits a whole line beside the unit `next` leads (as
   * retractLineEndForbidden's `admits`): a word moves down with the leader
   * across spaces only then. */
  admits: (moved: MovedAdvance) => boolean = () => true,
): CrossRunKinsokuRetraction {
  const { kinsoku } = context;
  const line = context.breakerState.currentLine;
  const firstCp = next.text.codePointAt(0);
  const last = line.at(-1);
  if (firstCp === undefined || !isText(last)) return { kind: 'none' };
  const forbidden = kinsoku.lineStartForbidden.has(firstCp);
  if (!forbidden && !(gluedMember && context.spaced !== undefined && gluedMemberMayRetract(next, kinsoku))) {
    return { kind: 'none' };
  }
  const point = kinsoku.enabled
    ? lineRetractionPoint(context.breakerState, kinsoku, context.spaced, next.text, true,
      (point) => admits(retractedAdvance(context, point))) : 'none';
  if (gluedMember && (typeof point === 'string' || !breakOpportunity(line, point))) return { kind: 'none' };
  if (!forbidden && !gluedByTablesOnly(line, next, kinsoku) && !gluedMember!.unitFits()) return { kind: 'none' };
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
  admits: (moved: MovedAdvance) => boolean,
): CrossRunKinsokuRetraction {
  const { kinsoku } = context;
  const line = context.breakerState.currentLine;
  // The rest of a word of WORD_KOREAN_WORD_BREAKS leads the next line where
  // the word was cut, whatever stands there.
  const last = line.at(-1);
  if (next.wholeWord && isText(last) && last.src !== undefined && last.src.segIndex === next.src?.segIndex) return { kind: 'none' };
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
