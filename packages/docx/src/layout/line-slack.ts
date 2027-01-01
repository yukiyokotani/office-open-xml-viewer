// Where the slack of a line goes: word gaps, characters, kashida, and the
// spaces at its end.
import {
  wordEastAsianAutoSpaceJustifiedMaximumPt,
  wordLineEndSpaceHangs,
  wordMode15JustifiedSpaceMaximumPt,
} from './line-compatibility.js';
import { enumerateGaps, graphemeClusterOffsets, isSeaGraphemeExtend } from '@silurus/ooxml-core';
import type { DistributeResult, SegStretch } from '../text-distribute.js';
import type { KashidaLevel } from '../kashida-justify.js';
import {
  finiteNonNegative,
  type MeasuredLinePlanSegment,
  type MeasuredTextPlanSegment,
  type PlanLineInput,
} from './line-plan-input.js';

export function segmentWidth(segment: MeasuredLinePlanSegment): number {
  return finiteNonNegative(segment.measuredWidthPt, 'segment.measuredWidthPt');
}

export function distributionSegments(
  segments: readonly MeasuredLinePlanSegment[],
  bidi: boolean,
  wordWrap: boolean,
): readonly { text?: string }[] {
  // Zero-advance anchor hosts among the line's trailing hanging spaces are no
  // content cell: the spaces stay line-end spaces (WORD_LINE_END_SPACE_HANGS).
  // Elsewhere, and on lines outside the rule, a host keeps its cell, as the
  // mode-15 gap plan counts it.
  let suffixStart = segments.length;
  let hanging = false;
  while (suffixStart > 0) {
    const segment = segments[suffixStart - 1];
    if (segment?.kind === 'anchor-host') {
      suffixStart -= 1;
      continue;
    }
    if (segment?.kind !== 'text') break;
    const visible = hangingSpaceVisibleLength(segment.text);
    if (visible < segment.text.length) hanging = true;
    if (visible > 0) break;
    suffixStart -= 1;
  }
  const hostsAreHanging = hanging && wordLineEndSpaceHangs(bidi, wordWrap);
  // A list label and its separator space keep their natural advance: the
  // slack goes to the body's opportunities (measured against LibreOffice).
  return segments.map((segment, index) => segment.kind === 'text' && !segment.fixedPitch
    && !segment.listLabel
    ? { text: segment.text }
    : hostsAreHanging && index >= suffixStart && segment.kind === 'anchor-host' ? { text: '' } : {});
}

const EAST_ASIAN_CELL = '[\\u3001-\\u9fff\\uac00-\\ud7a3\\uf900-\\ufaff\\uff00-\\uffef\\p{Script=Han}]';
/** A U+3000 before the last character of the line with no East Asian
 * character next to its run of spaces, on either side. */
const LATIN_IDEOGRAPHIC_SPACE = new RegExp(
  `(?<!${EAST_ASIAN_CELL}\\p{Grapheme_Extend}*[ \\u3000]*)\\u3000(?=[ \\u3000]*(?!${EAST_ASIAN_CELL})[^ \\u3000])`, 'gu');

/** WORD_JUSTIFIED_STRETCH_ORDER: the segments with a letter, which opens no
 * gap, for every U+3000 that keeps its width in mode 15. */
export function withoutLatinIdeographicSpaces(segments: readonly { text?: string }[]): readonly { text?: string }[] {
  if (!segments.some(({ text }) => text?.includes('\u3000'))) return segments;
  const closed = segments.map(({ text }) => text ?? '\ufffc').join('').replace(LATIN_IDEOGRAPHIC_SPACE, 'x');
  let end = 0;
  return segments.map(({ text }) => {
    const start = end;
    end += text?.length ?? 1;
    return text === undefined ? {} : { text: closed.slice(start, end) };
  });
}

/** {@link WORD_THAI_DISTRIBUTE_PROPORTIONAL_SPREAD} weights: the advance of
 * the grapheme cluster ending at a gap's code point (its base and the Thai
 * marks UAX #29 attaches to it, across formatting seams), or of the space at
 * the gap. `undefined` keeps the equal per-gap spread: the rule covers only
 * the measured line class, horizontal left-to-right text runs of Thai and
 * printable ASCII without character spacing, scaling, fitText or ruby, where
 * Thai meets other text only at a space, and every cut the gaps make starts
 * a retained cluster. Advances come from the retained clusters, so no text
 * is shaped again; work is linear in the line's code points. */
export function thaiProportionalClusterAdvance(
  segments: readonly MeasuredLinePlanSegment[],
  bidi: boolean,
): ((segmentIndex: number, cpOffset: number) => number) | undefined {
  if (bidi) return undefined;
  const isThai = (cp: number): boolean => cp >= 0x0e00 && cp <= 0x0e7f;
  const codePoints: number[] = [];
  const advances: number[] = [];
  const segmentStart: number[] = [];
  let thai = false;
  for (const segment of segments) {
    segmentStart.push(codePoints.length);
    if (segment.kind !== 'text' || segment.fixedPitch || segment.fitText || segment.rubyBasePiece
      || segment.direction !== 'ltr' || (segment.writingMode ?? 'horizontal-tb') !== 'horizontal-tb'
      || (segment.characterSpacingPt ?? 0) !== 0 || (segment.characterScale ?? 1) !== 1
      || (segment.characterGridDeltaPt ?? 0) !== 0) {
      return undefined;
    }
    const clusterAdvance = new Map(segment.clusters.map((cluster) =>
      [cluster.range.start - segment.range.start, cluster.advancePt] as const));
    let utf16 = 0;
    for (const character of segment.text) {
      const cp = character.codePointAt(0)!;
      const previous = codePoints.at(-1);
      if (!isThai(cp) && (cp < 0x20 || cp > 0x7e)) return undefined;
      if (previous !== undefined && isThai(cp) !== isThai(previous) && cp !== 0x20 && previous !== 0x20) {
        return undefined;
      }
      // A Thai mark with no base (after a space or at the start) was not
      // measured; such a line keeps the equal spread.
      if (isSeaGraphemeExtend(cp) && (previous === undefined || previous === 0x20)) return undefined;
      // A gap after a Thai cluster or a space cuts before this code point.
      if (utf16 > 0 && previous !== undefined && (isThai(previous) || previous === 0x20)
        && !isSeaGraphemeExtend(cp) && !clusterAdvance.has(utf16)) {
        return undefined;
      }
      thai ||= isThai(cp);
      codePoints.push(cp);
      advances.push(clusterAdvance.get(utf16) ?? 0);
      utf16 += character.length;
    }
  }
  if (!thai) return undefined;
  return (segmentIndex, cpOffset) => {
    let index = (segmentStart[segmentIndex] ?? 0) + cpOffset;
    if (codePoints[index] === 0x20) return advances[index] ?? 0;
    let weight = 0;
    for (; index >= 0; index -= 1) {
      weight += advances[index] ?? 0;
      if (!isSeaGraphemeExtend(codePoints[index] ?? 0)) break;
    }
    return weight;
  };
}

/** Whether a justified line ended by a manual break widens inter-CJK
 * boundaries: Word leaves a space-free line ragged under the kashida types and
 * under thaiDistribute before compatibility mode 15. */
export function lineEndOpensCjkGaps(
  input: Pick<PlanLineInput, 'alignment' | 'lineEndJustificationBeforeMode15'>,
): boolean {
  if (kashidaLevel(input.alignment) !== null) return false;
  return !(input.alignment === 'thaiDistribute' && input.lineEndJustificationBeforeMode15 === true);
}

/** WORD_LINE_END_JUSTIFICATION character spread: `slackPt` shared equally
 * after every grapheme cluster of the line's content (spaces included) but the
 * visually last one. Content starts after the list label, the last tab and the
 * leading indent whitespace; hanging line-end spaces stay outside it. */
export function distributeCharacterSlack(
  segments: readonly MeasuredLinePlanSegment[],
  slackPt: number,
  firstContentIndex: number,
  visualOrder: readonly number[],
  spacesHang: boolean,
): DistributeResult | null {
  let start = firstContentIndex;
  segments.forEach((segment, index) => {
    if (segment.kind === 'tab' || (segment.kind === 'text' && segment.listLabel)) start = Math.max(start, index + 1);
  });
  // Visible code-point length per text segment, after hanging line-end spaces.
  const visibleLength = new Map<number, number>();
  let hangingSuffix = spacesHang;
  for (let index = segments.length - 1; index >= start; index -= 1) {
    const segment = segments[index]!;
    if (segment.kind !== 'text') {
      if (segment.kind !== 'anchor-host') hangingSuffix = false;
      continue;
    }
    const visible = hangingSuffix ? hangingSpaceVisibleLength(segment.text) : segment.text.length;
    visibleLength.set(index, visible);
    if (visible > 0) hangingSuffix = false;
  }
  // Split points (code-point indexes of cluster starts) and unit counts.
  const units = new Map<number, number[]>();
  let total = 0;
  for (let index = start; index < segments.length; index += 1) {
    const segment = segments[index]!;
    if (segment.kind === 'anchor-host' || segment.kind === 'tab') continue;
    const visible = segment.kind === 'text' ? visibleLength.get(index) ?? segment.text.length : 1;
    if (visible === 0) continue;
    if (segment.kind !== 'text' || segment.fixedPitch) {
      // Opaque and fixed-pitch cells (fitText, character grid) stay whole.
      units.set(index, [0]);
      total += 1;
      continue;
    }
    // Retained cluster starts (UTF-16 offsets) within the visible text.
    const starts = segment.clusters
      .map((cluster) => cluster.range.start - segment.range.start)
      .filter((offset) => offset < visible);
    if (starts.length === 0) continue;
    units.set(index, starts);
    total += starts.length;
  }
  if (total < 2 || !(slackPt > 0)) return null;
  const visuallyLast = [...visualOrder].reverse().find((index) => units.has(index));
  const indexes = [...units.keys()];
  const { closed, boundaries } = characterSpreadBoundaries(segments, indexes);
  // A cut needs a retained cluster start that is also a UAX #29 boundary of
  // the contiguous text; offsets become code points for the stretch plan.
  for (const index of indexes) {
    const segment = segments[index]!;
    const allowed = boundaries.get(index);
    if (segment.kind !== 'text' || segment.fixedPitch || !allowed) continue;
    const codePointAt = new Map<number, number>();
    let utf16 = 0;
    [...segment.text].forEach((character, codePoint) => { codePointAt.set(utf16, codePoint); utf16 += character.length; });
    const [first, ...rest] = units.get(index)!;
    units.set(index, [first!, ...rest.filter((offset) => allowed.has(offset))].map((offset) => codePointAt.get(offset)!));
  }
  const trailingGaps = new Set(indexes.filter((index) => index !== visuallyLast && !closed.has(index)));
  const gapCount = [...units.values()].reduce((sum, starts) => sum + starts.length - 1, 0) + trailingGaps.size;
  if (gapCount === 0) return null;
  const perGap = slackPt / gapCount;
  const perSeg = new Map<number, SegStretch>();
  for (const [index, starts] of units) {
    const splitBefore = starts.slice(1);
    perSeg.set(index, {
      splitBefore,
      internalStretch: perGap * splitBefore.length,
      trailingGap: trailingGaps.has(index),
    });
  }
  return { perGap, perSeg };
}

/** Character-spread boundaries of the unit-bearing segments (`indexes`, in
 * logical order), from UAX #29 over each stretch of contiguous text so they
 * keep their full context: per text segment, its grapheme boundaries as local
 * UTF-16 offsets, and the segments whose seam with the next one opens no gap.
 * A seam is closed inside one fitText region (§17.3.2.14) or where a grapheme
 * cluster continues across a formatting seam (a base and a combining mark, a
 * regional-indicator pair or an emoji ZWJ sequence in separate runs). */
function characterSpreadBoundaries(
  segments: readonly MeasuredLinePlanSegment[],
  indexes: readonly number[],
): { closed: Set<number>; boundaries: Map<number, Set<number>> } {
  const closed = new Set<number>();
  const boundaries = new Map<number, Set<number>>();
  let chain: number[] = [];
  const flush = (): void => {
    if (chain.length === 0) return;
    let text = '';
    const starts: number[] = [];
    for (const index of chain) {
      starts.push(text.length);
      text += (segments[index] as MeasuredTextPlanSegment).text;
    }
    // Sorted offsets, partitioned among the segments with one forward cursor.
    const offsets = graphemeClusterOffsets(text);
    let cursor = 0;
    chain.forEach((index, at) => {
      const start = starts[at]!;
      const end = starts[at + 1] ?? text.length;
      const local = new Set<number>();
      while (cursor < offsets.length && offsets[cursor]! < end) {
        if (offsets[cursor]! >= start) local.add(offsets[cursor]! - start);
        cursor += 1;
      }
      boundaries.set(index, local);
      if (at + 1 < chain.length && offsets[cursor] !== end) closed.add(index);
    });
    chain = [];
  };
  indexes.forEach((index, at) => {
    const segment = segments[index]!;
    const next = indexes[at + 1];
    const following = next === undefined ? undefined : segments[next];
    const region = segment.kind === 'text' ? segment.fitText?.regionIndex : undefined;
    if (region !== undefined && following?.kind === 'text' && following.fitText?.regionIndex === region) {
      closed.add(index);
    }
    if (segment.kind !== 'text' || segment.text === '') {
      flush();
      return;
    }
    chain.push(index);
    // Contiguous text: only zero-advance anchor hosts may sit between.
    const between = next === undefined ? [] : segments.slice(index + 1, next);
    if (following?.kind !== 'text' || between.some((other) => other.kind !== 'anchor-host')) flush();
  });
  flush();
  return { closed, boundaries };
}

/** Whether a 'word-or-centre' line that received no justification is centred:
 * it has visible text and no gap. A right-to-left line whose gaps the bidi
 * kernel leaves closed keeps its logical-start alignment instead. */
export function centresWithoutOpportunity(
  segments: readonly MeasuredLinePlanSegment[],
  distSegments: readonly { text?: string }[],
  bidi: boolean,
  firstContentIndex: number,
): boolean {
  if (!segments.some((segment) => segment.kind === 'text' && /\S/.test(segment.text))) return false;
  return !bidi
    || enumerateGaps(distSegments, { firstContentSi: firstContentIndex, lastDrawnSi: Infinity }).gaps.length === 0;
}

export interface RtlInteriorSpace {
  /** Segment whose trailing gap moves the next drawn segment over the space. */
  readonly owner: number;
  readonly widthPt: number;
}

export const isLineEndSpaces = (segment: MeasuredLinePlanSegment | undefined): boolean =>
  segment?.kind === 'text' && /^ +$/u.test(segment.text);

/** Whether the spaces that end a soft-wrapped line are part of it rather than
 * hang: spaces of a run against the paragraph's direction that follow a run of
 * the other direction or, before mode 15, the right-to-left text of their own
 * run on a right-to-left line (lineLevelParts). */
export function endSpacesStayInLine(segments: readonly MeasuredLinePlanSegment[], baseRtl: boolean, beforeMode15: boolean): boolean {
  const runRtl = (segment: MeasuredLinePlanSegment | undefined) => segment?.kind === 'text' && segment.rtl === true;
  const last = segments.at(-1);
  if (runRtl(last) === baseRtl) return false;
  return isLineEndSpaces(last) ? runRtl(segments.at(-2)) === baseRtl : baseRtl && beforeMode15;
}

/** WORD_RTL_LINE_END_SPACE_HANGS: where a right-to-left line's line-end
 * U+0020 spaces are drawn. Spaces at the line's right extreme (spaces-only
 * segments drawn rightmost, then the right end of a left-to-right segment)
 * and at its left extreme (spaces-only segments drawn leftmost, then the left
 * end of a right-to-left segment) can hang; the others are drawn between
 * segments. The single resolver for justification, placement and absorption. */
export function resolveRtlLineEndSpaces(
  segments: readonly MeasuredLinePlanSegment[],
  visual: Readonly<{ order: readonly number[]; rtl: readonly boolean[] }>,
): { rightPt: number; leftPt: number; interior: RtlInteriorSpace[] } {
  const trailing = new Map<number, { widthPt: number; spacesOnly: boolean }>();
  for (let index = segments.length - 1; index >= 0; index -= 1) {
    const segment = segments[index]!;
    if (segment.kind === 'anchor-host') continue;
    if (segment.kind !== 'text') break;
    const visible = hangingSpaceVisibleLength(segment.text, (code) => code === 0x20);
    const widthPt = segment.clusters
      .filter((cluster) => cluster.range.start >= segment.range.start + visible)
      .reduce((sum, cluster) => sum + cluster.advancePt, 0);
    if (widthPt > 0) trailing.set(index, { widthPt, spacesOnly: visible === 0 });
    if (visible > 0) break;
  }
  const order = visual.order.filter((index) => segments[index]?.kind !== 'anchor-host');
  const hung = new Set<number>();
  // Walk inward from one extreme: spaces-only segments hang there; the first
  // visible segment hangs its spaces only when it draws them on this side.
  const hangFrom = (positions: readonly number[], drawsSpacesHere: (index: number) => boolean): number => {
    let widthPt = 0;
    for (const index of positions) {
      const space = trailing.get(index);
      if (!space || hung.has(index)) break;
      if (!space.spacesOnly && !drawsSpacesHere(index)) break;
      widthPt += space.widthPt;
      hung.add(index);
      if (!space.spacesOnly) break;
    }
    return widthPt;
  };
  const rightPt = hangFrom([...order].reverse(), (index) => visual.rtl[index] !== true);
  const leftPt = hangFrom(order, (index) => visual.rtl[index] === true);
  const interior: RtlInteriorSpace[] = [];
  for (const [index, { widthPt, spacesOnly }] of trailing) {
    if (hung.has(index)) continue;
    const position = order.indexOf(index);
    const owner = spacesOnly || visual.rtl[index] !== true ? index : order[position - 1];
    if (owner !== undefined) interior.push({ owner, widthPt });
  }
  return { rightPt, leftPt, interior };
}

export function kashidaLevel(alignment: string | undefined): KashidaLevel | null {
  if (alignment === 'lowKashida') return 'low';
  if (alignment === 'mediumKashida') return 'medium';
  if (alignment === 'highKashida') return 'high';
  return null;
}

/** UTF-16 length of `text` without the trailing U+0020/U+3000 spaces that
 * hang under WORD_LINE_END_SPACE_HANGS. */
export function hangingSpaceVisibleLength(
  text: string,
  hangs: (code: number) => boolean = (code) => code === 0x20 || code === 0x3000,
): number {
  // A backward scan: a trailing-anchored regex rescans interior space runs.
  let end = text.length;
  while (end > 0 && hangs(text.charCodeAt(end - 1))) end -= 1;
  return end;
}

/** Code-point cut after each U+0020 of a segment -> how much wider
 * WORD_JUSTIFIED_STRETCH_ORDER lets that space grow before any other gap. */
function spaceStretchRooms(segment: MeasuredTextPlanSegment, beforeMode15: boolean): ReadonlyMap<number, number> {
  const rooms = new Map<number, number>();
  if (!segment.text.includes(' ')) return rooms;
  let cut = 0;
  for (const { range, advancePt } of segment.clusters) {
    const text = segment.text.slice(range.start - segment.range.start, range.end - segment.range.start);
    cut += [...text].length;
    if (text !== ' ') continue;
    const widestPt = segment.widestSpacePt ?? (beforeMode15 ? advancePt : wordMode15JustifiedSpaceMaximumPt(advancePt));
    rooms.set(cut, Math.max(0, widestPt - advancePt));
  }
  return rooms;
}

/** What each of `rooms` takes of `slackPt`: all it holds while there is slack
 * for all of them. Otherwise mode 15 fills them in proportion, and before it
 * the largest gives way first, until what is left is the same for all. */
function filledRooms(rooms: readonly number[], slackPt: number, beforeMode15: boolean): readonly number[] {
  const totalPt = rooms.reduce((sum, room) => sum + room, 0);
  if (slackPt >= totalPt) return rooms;
  if (!beforeMode15) return rooms.map((room) => slackPt * room / totalPt);
  const descending = [...rooms].sort((left, right) => right - left);
  let sumPt = -slackPt;
  let leftPt = 0;
  for (let count = 1; count <= descending.length; count += 1) {
    sumPt += descending[count - 1]!;
    leftPt = sumPt / count;
    if (leftPt >= (descending[count] ?? 0)) break;
  }
  return rooms.map((room) => Math.max(0, room - leftPt));
}

/** WORD_JUSTIFIED_STRETCH_ORDER: gives `slackPt` to the openings that
 * `distribution` found on the line and to its automatic gaps, which are
 * openings too. The spaces, then with `gapsFirst` those gaps, first take the
 * room each has. */
export function inStretchOrder(
  distribution: DistributeResult | null,
  segments: readonly MeasuredLinePlanSegment[],
  slackPt: number,
  { beforeMode15, gapsFirst, afterLastTab }: Readonly<{
    beforeMode15: boolean; gapsFirst: boolean; afterLastTab: number;
  }>,
): DistributeResult | null {
  const perSeg = new Map<number, SegStretch & { gapDeltas: number[]; trailingDelta: number }>();
  /** A gap that widens before the others: a cut of its segment, or (-1) the segment's end. */
  const spaces: { stretch: { gapDeltas: number[]; trailingDelta: number }; at: number; roomPt: number }[] = [];
  const automatic: typeof spaces = [];
  let openings = 0;
  for (const [index, { splitBefore, trailingGap }] of distribution?.perSeg ?? []) {
    const segment = segments[index]!;
    const stretch = {
      splitBefore, trailingGap, internalStretch: 0, gapDeltas: splitBefore.map(() => 0), trailingDelta: 0,
    };
    perSeg.set(index, stretch);
    openings += splitBefore.length + (trailingGap ? 1 : 0);
    if (segment.kind !== 'text') continue;
    const rooms = spaceStretchRooms(segment, beforeMode15);
    if (rooms.size === 0) continue;
    splitBefore.forEach((cut, at) => {
      const roomPt = rooms.get(cut) ?? 0;
      if (roomPt > 0) spaces.push({ stretch, at, roomPt });
    });
    const roomPt = trailingGap ? rooms.get([...segment.text].length) ?? 0 : 0;
    if (roomPt > 0) spaces.push({ stretch, at: -1, roomPt });
  }
  segments.forEach((segment, index) => {
    if (index <= afterLastTab || segment.kind !== 'text' || !segment.autoSpace) return;
    // The gap belongs to the text before it, like any gap between two segments.
    let owner = index - 1;
    while (owner > 0 && segments[owner]!.kind === 'anchor-host') owner -= 1;
    let stretch = perSeg.get(owner);
    if (!stretch) {
      stretch = { splitBefore: [], trailingGap: false, internalStretch: 0, gapDeltas: [], trailingDelta: 0 };
      perSeg.set(owner, stretch);
    }
    if (!stretch.trailingGap) {
      stretch.trailingGap = true;
      openings += 1;
    }
    const roomPt = wordEastAsianAutoSpaceJustifiedMaximumPt(segment.autoSpace.naturalPt)
      - segment.autoSpace.appliedPt;
    if (gapsFirst && roomPt > 0) automatic.push({ stretch, at: -1, roomPt });
  });
  if (openings === 0) return null;
  let restPt = slackPt;
  for (const stage of [spaces, automatic]) {
    const taken = filledRooms(stage.map(({ roomPt }) => roomPt), restPt, beforeMode15);
    stage.forEach(({ stretch, at }, index) => {
      if (at < 0) stretch.trailingDelta += taken[index]!;
      else stretch.gapDeltas[at]! += taken[index]!;
      restPt -= taken[index]!;
    });
  }
  const eachPt = Math.max(0, restPt) / openings;
  for (const stretch of perSeg.values()) {
    stretch.gapDeltas = stretch.gapDeltas.map((byPt) => byPt + eachPt);
    stretch.internalStretch = stretch.gapDeltas.reduce((sum, byPt) => sum + byPt, 0);
    if (stretch.trailingGap) stretch.trailingDelta += eachPt;
  }
  return { perGap: 0, perSeg };
}


/** Logical source presence is independent of acquired advance: authored
 * tracking may make an atomic U+0020 exactly zero-width. Match the existing
 * terminal walk through empty text and zero-advance anchor carriers. */
export function hasLogicalTailSpace(segments: readonly MeasuredLinePlanSegment[]): boolean {
  for (let index = segments.length - 1; index >= 0; index--) {
    const segment = segments[index]!;
    if (segment.kind === 'anchor-host') continue;
    if (segment.kind !== 'text') return false;
    if (segment.text.length > 0) return segment.text.endsWith(' ');
  }
  return false;
}

/** Advance of a line's trailing separator: the clusters after each final text
 * segment's visible prefix (`visibleLength`), across trailing segments that
 * hold only separators and zero-advance anchor hosts. */
export function trailingAdvancePt(
  segments: readonly MeasuredLinePlanSegment[],
  visibleLength: (text: string) => number,
): number {
  let advancePt = 0;
  for (let index = segments.length - 1; index >= 0; index -= 1) {
    const segment = segments[index];
    if (segment?.kind === 'anchor-host') continue;
    if (segment?.kind !== 'text') break;
    const visible = visibleLength(segment.text);
    advancePt += segment.clusters.filter(cluster =>
      cluster.range.start >= segment.range.start + visible)
      .reduce((sum, cluster) => sum + cluster.advancePt, 0);
    if (visible > 0) break;
    // WORD_KERNED_SPACE_PAIRS: a separator-only piece shifted by its seam pair
    // with the glyph before it hangs that pair too, as a piece measured with
    // its own trailing space does.
    if (/^ +$/u.test(segment.text)) advancePt += segment.leadingSeamPairPt ?? 0;
  }
  return advancePt;
}
