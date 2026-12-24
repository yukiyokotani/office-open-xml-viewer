// WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND and, before mode 15,
// WORD_LINE_END_PUNCTUATION_OVERHANG keep full-width punctuation at its natural
// cell. Each mark carries a compression capacity
// (LayoutTextSeg.punctuationCompressionCapacities); a line that overflows is
// admitted by the rule's arithmetic and then takes its overflow from the marks
// on it.
//
// One invariant keeps paint safe: the glyph part of a capacity is exactly the
// compression the unconditional path computes for that mark, after all of its
// passes (ink clearance, closing-pair retention, contextual floors), and an
// admitted line applies at most that amount at the same place. A mark that
// path never compresses (ON_DEMAND_LEADING_BLANK_SHARE) gives at most the
// blank measured beside its ink. Only blank space is added: half the run
// spacing, half the grid delta and the automatic East Asian/Latin gap.

import { graphemeClusterOffsets } from '@silurus/ooxml-core';
import { independentTextShapeRequest } from '../layout/text.js';
import {
  autoSpaceLeadingAdvancePx, contextualHorizontalGraphemeAdvances, segmentCharacterGridDeltaPx, tightHorizontalGraphemeInk,
} from './advance.js';
import type { DocGridCtx, LayoutImageSeg, LayoutMathSeg, LayoutSeg, LayoutTabSeg, LayoutTextSeg } from './model.js';
import { segmentPunctuationRange } from './language-parts.js';
import { wordLineOverflowShares } from '../layout/line-compatibility.js';
import { ON_DEMAND_LEADING_BLANK_SHARE, isFullWidthJapaneseKana, isKorean } from './text-runs.js';

type LineItem = LayoutTextSeg | LayoutImageSeg | LayoutMathSeg | LayoutTabSeg;

/** Turn the compressions the unconditional path settled for a gated
 * paragraph into deferred capacities: nothing is applied until a line is
 * admitted (segment-builder.ts, after every compression pass). A mark has an
 * entry where that path has one; the marks it passes over, those that give way
 * before their ink and those `eligible` in a run with positive spacing
 * (wordDocumentCharacterCompressionApplies), and kana are added here
 * ({@link blankCapacities}). 、, 。 and ・ of a Korean run give nothing
 * (WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND), which before mode 15
 * (`overhangs`) is not measured. */
export function deferPunctuationCompressions(
  segs: readonly LayoutSeg[],
  eligible: (grapheme: string) => boolean,
  overhangs = false,
): void {
  let previous: LayoutSeg | undefined;
  for (const seg of segs) {
    const before = previous;
    previous = seg;
    // A fitText region or a ruby cell keeps its width (its spacing and marks
    // are inside it) and lends nothing; it keeps the unconditional path.
    if (!('text' in seg) || fixedWidth(seg)) continue;
    const capacities = [
      ...(seg.punctuationCompressions ?? [])
        .filter((entry) => entry.adjustmentPt <= 0 && !isFullWidthJapaneseKana(seg.text[entry.end - 1]!))
        .map((entry) => Object.freeze({ end: entry.end, adjustmentPt: entry.adjustmentPt })),
      ...blankCapacities(seg, before, eligible),
    ].filter(({ end }) => overhangs || !'、。・'.includes(seg.text[end - 1]!) || !isKorean(seg.languageRanges
      ? segmentPunctuationRange(seg, end - 1)?.langEastAsia : seg.eastAsiaLanguage))
      .sort((left, right) => left.end - right.end);
    seg.punctuationCompressions = undefined;
    seg.punctuationCompressionCapacities = capacities.length > 0 ? Object.freeze(capacities) : undefined;
    if (overhangs && capacities.length > 0) seg.punctuationOverhangs = true;
  }
}

/** The capacities of the marks of `seg` the unconditional path passes over:
 * half of a full ideographic cell, on each side of the ink (before it by
 * ON_DEMAND_LEADING_BLANK_SHARE) no more than the blank there, less what the
 * platform's own kerning took from the mark or from the character before it,
 * and, as inside a run (capacityPx), half of the negative spacing with which
 * the segment before it reaches into that blank; and a sixteenth of the em
 * for an `eligible` kana. */
function blankCapacities(seg: LayoutTextSeg, previous: LayoutSeg | undefined, eligible: (grapheme: string) => boolean): Capacity[] {
  const capacities: Capacity[] = [];
  const spaced = (seg.charSpacing ?? 0) > 0;
  let contextual: ReadonlyMap<number, number> | undefined;
  let cellPt: number | undefined;
  for (let index = 0; index < seg.text.length; index += 1) {
    const mark = seg.text[index]!;
    const end = index + 1;
    if (isFullWidthJapaneseKana(mark)) {
      if (eligible(mark)) capacities.push(Object.freeze({ end, adjustmentPt: -seg.fontSize * (seg.charScale ?? 1) / 16, weight: 1 / 8 }));
      continue;
    }
    const share = ON_DEMAND_LEADING_BLANK_SHARE.get(mark) ?? (spaced && eligible(mark) ? 0 : undefined);
    if (share === undefined) continue;
    const ink = tightHorizontalGraphemeInk(seg, mark, index);
    if (ink === undefined) {
      if (spaced) capacities.push(Object.freeze({ end, adjustmentPt: 0, leadingShare: share }));
      continue;
    }
    if (cellPt === undefined) {
      const cell = seg.textLayoutService!.shape({
        ...independentTextShapeRequest(seg.textShapeRequest!, '\u4e00'),
        fontHint: 'eastAsia', measure: true, clusterGeometry: false,
      });
      cellPt = cell.spans[0]?.fontRoute.fingerprint === ink.route ? cell.advancePt * (seg.charScale ?? 1) : 0;
      contextual = contextualHorizontalGraphemeAdvances(seg);
    }
    // A mark on a proportional advance has no blank to give.
    if (!(cellPt > 0) || ink.advancePt < cellPt - 1e-6) continue;
    const before = index > 0 ? tightHorizontalGraphemeInk(seg, seg.text[index - 1]!, index - 1)?.advancePt : undefined;
    const kernedPt = [[end, ink.advancePt] as const, [index, before] as const].reduce((sum, [position, advancePt]) =>
      sum + (advancePt === undefined ? 0 : Math.max(0, advancePt - (contextual?.get(position) ?? advancePt))), 0);
    const reachPt = index === 0 && previous !== undefined && 'text' in previous ? Math.max(0, -(previous.charSpacing ?? 0)) / 2 : 0;
    const leadingPt = Math.max(0, Math.min(ink.xMinPt, cellPt / 2 * share) - kernedPt * share - reachPt);
    const trailingPt = Math.max(0, Math.min(ink.advancePt - ink.xMaxPt, cellPt / 2 * (1 - share)) - kernedPt * (1 - share));
    const totalPt = leadingPt + trailingPt;
    if (totalPt > 0) capacities.push(Object.freeze({ end, adjustmentPt: -totalPt, leadingShare: leadingPt / totalPt }));
  }
  return capacities;
}

/** A resolved tab is a hard boundary: compression before its stop never
 * buys room after it, so only what follows the line's last tab lends
 * capacity, whatever the tab's alignment (an aligned cell that overflows
 * has already been fitted back to the pen). */
export function isTabBoundary(item: LayoutSeg): boolean {
  return 'isTab' in item;
}

/** The width (px) the marks of `items` give at most (the glyph part of each
 * capacity, without the blank its spacing and grid add; what the
 * unconditional path takes, and the marks of ON_DEMAND_LEADING_BLANK_SHARE,
 * which that path leaves alone): after
 * the last tab of a placed line, or up to the next tab or line break of the
 * content that follows a tab (`following`). */
export function settledCompressionPx(items: Iterable<LayoutSeg>, scale: number, following = false): number {
  let px = 0;
  for (const item of items) {
    if ('isTab' in item) {
      if (following) break;
      px = 0;
      continue;
    }
    if ('lineBreak' in item) break;
    if (!('text' in item)) continue;
    for (const entry of item.punctuationCompressionCapacities ?? []) {
      if (entry.adjustmentPt < 0) px -= entry.adjustmentPt * scale;
    }
  }
  return px;
}

/** Text in an atomic cell whose advance the line cannot shorten: a
 * §17.3.2.14 fitText region (its width is fixed), or a §17.3.3.25 ruby run
 * (its cell keeps the width of its guide, ruby-cell.ts, so a shorter base
 * would let the guides overlap). */
function fixedWidth(seg: LayoutTextSeg): boolean {
  return seg.fitTextRegionIndex !== undefined || seg.fitTextVal !== undefined || seg.rubyGroup !== undefined;
}

/** Whether the blank before the first mark of the next segment can close: it
 * draws the mark towards the text before it, so a line start, a tab, an
 * object or a fixed-width unit leaves it. A ・ that starts the line gives
 * half as much for that reason, as in Word. */
export function closesLeadingBlank(previous: LayoutSeg | undefined): boolean {
  return previous !== undefined && 'text' in previous && previous.text.length > 0 && !fixedWidth(previous);
}

/** The first segment of a fixed-width unit: a ruby cell's first member, or
 * a fitText region's first segment. */
function startsFixedUnit(seg: LayoutTextSeg): boolean {
  if (seg.rubyGroup !== undefined || seg.placedUnit !== undefined) {
    return (seg.placedUnitIndex ?? seg.rubyPieceIndex ?? 0) === 0;
  }
  return seg.fitTextRegionIndex === undefined || seg.fitTextRegionStart === true;
}

/** Whether the character at `start` of `seg` only goes on with a fixed-width
 * unit, which counts as one character. */
export function continuesFixedUnit(seg: LayoutTextSeg, start: number): boolean {
  return fixedWidth(seg) && (start > 0 || !startsFixedUnit(seg));
}

type Capacity = NonNullable<LayoutTextSeg['punctuationCompressionCapacities']>[number];

/** The capacity of one mark (px): what the selected face lets it lose, and
 * half of what the run spacing and a linesAndChars grid add to its cell
 * (WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND: half of the gridded cell, so
 * less than half an em on a narrowed grid and more on a widened one; the
 * grid controls with a trailing digit unit, whose admission only the marks
 * bound, pin it from charSpace -3426 to 6752). */
function capacityPx(
  seg: LayoutTextSeg, entry: Capacity, scale: number, grid: DocGridCtx | undefined, leadingCloses: boolean,
): number {
  // The mark's effective run spacing: twice the authored spacing for a
  // double-width mark (WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH).
  const px = Math.max(0, (-entry.adjustmentPt + ((seg.charSpacing ?? 0) + (entry.balancedSpacingPt ?? 0)) / 2) * scale
    + segmentCharacterGridDeltaPx(seg, grid, scale) / 2);
  return entry.end === 1 && !leadingCloses ? px * (1 - (entry.leadingShare ?? 0)) : px;
}

/** What a mark counts in the expansion term of
 * WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND: its capacity in half cells. */
function markWeight(entry: Capacity, leadingCloses: boolean): number {
  return (entry.weight ?? 1) * (entry.end === 1 && !leadingCloses ? 1 - (entry.leadingShare ?? 0) : 1);
}

/** The WORD_EAST_ASIAN_AUTO_SPACE gap (px) before `seg` when text precedes it
 * on the line. WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND takes it as one
 * more cell of the line whose width an admitted overflow closes with the
 * marks: in the grid controls with autoSpaceDE/DN on, a digit unit mid-line
 * (a gap on each side) or last on the line moves each threshold by exactly
 * that, to within one 5-twip step. */
function autoSpaceGapPx(seg: LayoutTextSeg, scale: number, afterText: boolean): number {
  return afterText && !fixedWidth(seg) ? Math.max(0, autoSpaceLeadingAdvancePx(seg, scale)) : 0;
}

/** Graphemes of `text` that continue a Latin word (an ASCII letter or digit
 * after another). No justification gap opens inside such a word, so they are
 * no cells of the line (WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND): with the
 * digit unit mid-line or last in the grid controls, every threshold follows N
 * counted this way, while counting every grapheme admits too little. See also
 * {@link trailingLatinWordStart}. */
export function latinWordContinuations(text: string): number {
  let count = 0;
  for (let index = 1; index < text.length; index += 1) {
    if (isLatinWordUnit(text.charCodeAt(index)) && isLatinWordUnit(text.charCodeAt(index - 1))) count += 1;
  }
  return count;
}

/** Offset of the Latin word that ends `text` (see
 * {@link latinWordContinuations}), or undefined when `text` does not end in
 * one. Such a word wraps whole, so it is the candidate cell p of the rule. */
export function trailingLatinWordStart(text: string): number | undefined {
  let start = text.length;
  while (start > 0 && isLatinWordUnit(text.charCodeAt(start - 1))) start -= 1;
  return start < text.length ? start : undefined;
}

/** The candidate cell p (px) of a unit of `pieces`: the Latin word that ends
 * it, across formatting seams (a word split into runs is still one word), or
 * else its last grapheme. `advance` measures a prefix of a piece; `measuredTexts`
 * gives the measured text of each piece (a prefix of its text). */
export function onDemandCandidateCellPx(
  pieces: readonly LineItem[],
  advance: (seg: LayoutTextSeg, text: string) => number,
  measuredTexts?: readonly (string | undefined)[],
): number {
  let cell = 0;
  for (let index = pieces.length - 1; index >= 0; index -= 1) {
    const piece = pieces[index]!;
    if (!('text' in piece)) break;
    // A piece is read at its measured text (a prefix of its segment, less a
    // hanging space suffix) where the caller gives one.
    const text = measuredTexts?.[index] ?? piece.text;
    if (text.length === 0) break;
    const start = trailingLatinWordStart(text);
    if (start === undefined) {
      if (index === pieces.length - 1) {
        const lastStart = graphemeClusterOffsets(text).at(-1) ?? 0;
        cell = advance(piece, text) - advance(piece, text.slice(0, lastStart));
      }
      break;
    }
    cell += advance(piece, text) - (start > 0 ? advance(piece, text.slice(0, start)) : 0);
    if (start > 0) break;
  }
  return cell;
}

/** The capacity (px) of a ・：； that ends `text`, a prefix of `seg`: it gives
 * nothing to keep itself on the line (WORD_LINE_END_PUNCTUATION_OVERHANG). */
export function onDemandCentredEndPx(
  seg: LayoutTextSeg, text: string, scale: number, grid: DocGridCtx | undefined,
): number {
  const entry = seg.punctuationCompressionCapacities?.find((mark) => mark.end === text.length);
  return entry !== undefined && entry.leadingShare !== undefined && entry.leadingShare < 1
    ? capacityPx(seg, entry, scale, grid, true) : 0;
}

/** WORD_LINE_END_PUNCTUATION_OVERHANG: whether the text of `pieces`, a line and
 * the content that would end it `overflow` (px) past the band, may cross the
 * band's end where it does. The cells after the one that crosses it must be
 * bound to it: by `forbidden`, or as letters of one Latin word. */
export function onDemandOverhangAdmits(
  pieces: readonly LineItem[],
  advance: (seg: LayoutTextSeg, text: string) => number,
  scale: number,
  overflow: number,
  forbidden: (before: string, lead: number) => boolean,
  measuredTexts?: readonly (string | undefined)[],
): boolean {
  let end = overflow;
  let cell: { text: string; px: number } | undefined;
  // The automatic gap `cell` starts with; it counts with the cell before it.
  let gapPx = 0;
  let continuesWord = false;
  for (let index = pieces.length - 1; index >= 0; index -= 1) {
    const piece = pieces[index]!;
    if (!('text' in piece)) return false;
    const text = measuredTexts?.[index] ?? piece.text;
    const starts = [0, ...graphemeClusterOffsets(text)];
    let width = advance(piece, text);
    for (let at = text.length > 0 ? starts.length - 1 : -1; at >= 0; at -= 1) {
      const startPx = starts[at]! > 0 ? advance(piece, text.slice(0, starts[at])) : 0;
      const before = { text: text.slice(starts[at], starts[at + 1]), px: width - startPx };
      width = startPx;
      const ownGapPx = at === 0 && index > 0 ? autoSpaceLeadingAdvancePx(piece, scale) : 0;
      if (cell !== undefined) {
        const word = isLatinWordUnit(before.text.charCodeAt(0)) && isLatinWordUnit(cell.text.charCodeAt(0));
        const bound = word || forbidden(before.text, cell.text.codePointAt(0)!);
        if (end - cell.px <= 1e-6) {
          return bound || (!continuesWord && end <= (before.px - ownGapPx + gapPx) / 2 + 1e-6);
        }
        if (!bound) return false;
        end -= cell.px;
        continuesWord = word;
      }
      cell = before;
      gapPx = ownGapPx;
    }
  }
  return false;
}

function isLatinWordUnit(code: number): boolean {
  return (code >= 0x30 && code <= 0x39) || (code >= 0x41 && code <= 0x5a) || (code >= 0x61 && code <= 0x7a);
}

/** Capacity, mark count and cell count of a line, in px. */
export interface OnDemandFacts {
  readonly capacity: number;
  readonly marks: number;
  readonly cells: number;
  /** The part of `capacity` that automatic gaps give. */
  readonly gaps: number;
  /** The automatic gaps before the last tab, if any: they give nothing
   * ({@link isTabBoundary}), but the gap model of the line counts them. */
  readonly gapsBeforeTab?: number;
}

/** Facts of the line placed so far. */
export function onDemandLineFacts(line: readonly LineItem[], scale: number, grid: DocGridCtx | undefined): OnDemandFacts {
  let capacity = 0, marks = 0, cells = 0, gaps = 0, gapsBeforeTab = 0;
  let earlierText = false;
  let endsLatinWord = false;
  let previous: LineItem | undefined;
  for (const item of line) {
    const leadingCloses = closesLeadingBlank(previous);
    if (!('text' in item) || item.text.length > 0) previous = item;
    if (!('text' in item)) {
      if (isTabBoundary(item)) {
        capacity = 0;
        marks = 0;
        gapsBeforeTab += gaps;
        gaps = 0;
      }
      cells += 1;
      earlierText = false;
      endsLatinWord = false;
      continue;
    }
    if (item.text.length === 0) continue;
    // A fitText region or ruby cell is one cell, as a picture or equation is:
    // it is admitted whole and its width does not grow with its graphemes.
    if (fixedWidth(item)) {
      if (startsFixedUnit(item)) cells += 1;
      earlierText = true;
      endsLatinWord = false;
      continue;
    }
    // A word split by a formatting seam continues across it.
    if (endsLatinWord && isLatinWordUnit(item.text.charCodeAt(0))) cells -= 1;
    endsLatinWord = isLatinWordUnit(item.text.charCodeAt(item.text.length - 1));
    for (const entry of item.punctuationCompressionCapacities ?? []) {
      const px = capacityPx(item, entry, scale, grid, leadingCloses);
      if (px === 0 && entry.leadingShare !== undefined) continue;
      capacity += px;
      marks += markWeight(entry, leadingCloses);
    }
    const gap = autoSpaceGapPx(item, scale, earlierText);
    if (gap > 0) {
      capacity += gap;
      gaps += gap;
      cells += 1;
    }
    cells += graphemeClusterOffsets(item.text).length + 1 - latinWordContinuations(item.text);
    earlierText = true;
  }
  return { capacity, marks, cells, gaps, ...(gapsBeforeTab > 0 ? { gapsBeforeTab } : {}) };
}

/** Facts of each prefix of `seg` placed after a line whose last item is text
 * (`afterText`); linear setup, constant-time lookups by UTF-16 prefix length. */
export function onDemandPrefixFacts(
  seg: LayoutTextSeg,
  scale: number,
  afterText: boolean,
  grid: DocGridCtx | undefined,
  afterLatinWord = false,
  leadingCloses = afterText,
): (prefixLength: number) => OnDemandFacts {
  const entries = seg.punctuationCompressionCapacities ?? [];
  const boundaries = [...graphemeClusterOffsets(seg.text), seg.text.length];
  const gap = autoSpaceGapPx(seg, scale, afterText);
  // Latin-word continuations before each UTF-16 offset.
  const continuations = new Uint32Array(seg.text.length + 1);
  for (let index = 1; index <= seg.text.length; index += 1) {
    continuations[index] = continuations[index - 1]! + (index >= 2
      && isLatinWordUnit(seg.text.charCodeAt(index - 1)) && isLatinWordUnit(seg.text.charCodeAt(index - 2)) ? 1 : 0);
  }
  return (prefixLength) => {
    let capacity = gap, marks = 0;
    for (const entry of entries) {
      if (entry.end > prefixLength) break;
      const px = capacityPx(seg, entry, scale, grid, leadingCloses);
      if (px === 0 && entry.leadingShare !== undefined) continue;
      capacity += px;
      marks += markWeight(entry, leadingCloses);
    }
    let cells = (gap > 0 ? 1 : 0)
      - (afterLatinWord && prefixLength > 0 && isLatinWordUnit(seg.text.charCodeAt(0)) ? 1 : 0);
    for (const boundary of boundaries) {
      if (boundary > prefixLength) break;
      cells += 1;
    }
    return { capacity, marks, cells: cells - continuations[Math.min(prefixLength, seg.text.length)]!, gaps: gap };
  };
}

/** Facts of `line` with the first `text` of each segment of `pieces` after it. */
export function onDemandUnitFacts(
  line: readonly LineItem[],
  pieces: readonly Readonly<{ segment: LayoutSeg; text: string }>[],
  scale: number,
  grid: DocGridCtx | undefined,
): OnDemandFacts {
  let { capacity, marks, cells, gaps, gapsBeforeTab = 0 } = onDemandLineFacts(line, scale, grid);
  let last: LayoutSeg | undefined = line.at(-1);
  let lastText = last !== undefined && 'text' in last ? last.text : '';
  for (const piece of pieces) {
    if (!('text' in piece.segment)) {
      if (isTabBoundary(piece.segment)) {
        gapsBeforeTab += gaps;
        capacity = marks = gaps = 0;
      }
      cells += 1;
      last = piece.segment;
      lastText = '';
      continue;
    }
    if (piece.text.length === 0) continue;
    const facts = onDemandPrefixFacts(piece.segment, scale, lastText.length > 0, grid,
      trailingLatinWordStart(lastText) !== undefined, closesLeadingBlank(last))(piece.text.length);
    capacity += facts.capacity;
    marks += facts.marks;
    cells += facts.cells;
    gaps += facts.gaps;
    last = piece.segment;
    lastText = piece.text;
  }
  return { capacity, marks, cells, gaps, ...(gapsBeforeTab > 0 ? { gapsBeforeTab } : {}) };
}

/** The part of a segment inside the line, when its last mark hangs past
 * the line end: marks ending after `end` take no share. */
export type OnDemandVisibleEnd = Readonly<{ segment: LayoutTextSeg; end: number }>;

/** Whitespace that hangs at a line end (U+0020, U+3000). */
const HANGING_LINE_END_SPACE = /[ \u3000]+$/u;

/** The end of a closed line, however it was built (a whole segment, a joined
 * unit, a split head or a later run after an admitted one): the width of its
 * hanging whitespace and the punctuation mark before that, if any, with the
 * width of both and whether the mark may be compressed. */
export function onDemandLineEnd(
  line: readonly LineItem[],
  advance: (seg: LayoutTextSeg, text: string) => number,
): Readonly<{ spacePx: number; mark?: OnDemandVisibleEnd & Readonly<{ advancePx: () => number; compressible: boolean }> }> {
  let spacePx = 0;
  for (let index = line.length - 1; index >= 0; index -= 1) {
    const item = line[index]!;
    if (!('text' in item)) break;
    const visible = item.text.replace(HANGING_LINE_END_SPACE, '');
    if (visible.length === 0) {
      spacePx += advance(item, item.text);
      continue;
    }
    if (visible !== item.text) spacePx += advance(item, item.text) - advance(item, visible);
    const end = graphemeClusterOffsets(visible).at(-1) ?? 0;
    const compressible = item.punctuationCompressionCapacities?.some((entry) => entry.end === visible.length) === true;
    if (!compressible && !/^\p{P}/u.test(visible.slice(end))) break;
    const hangingSpacePx = spacePx;
    const advancePx = (): number => hangingSpacePx + advance(item, visible) - advance(item, visible.slice(0, end));
    return { spacePx, mark: { segment: item, end, advancePx, compressible } };
  }
  return { spacePx };
}

/** Move `overflowPx` of an admitted line into the punctuation compressions of
 * its segments, in proportion to each mark's capacity, at the place the
 * unconditional path compresses it (the end of the mark) or, for its leading
 * share, before the mark, which moves towards the text before it whatever the
 * width of that text (a （ after a full stop starts before the stop), and an automatic
 * East Asian/Latin gap its own width. A mark past `visibleEnd`, and anything
 * after its segment (hanging whitespace), hangs and, as at admission, takes
 * none; nothing before the line's last tab takes any. wordLineOverflowShares
 * shares it out among the closing mark that ends the line, the line's U+0020
 * of the room `spacesPx`, which the caller narrows, the other marks and, with
 * `overhangs`, half of the gaps; without it a gap gives like a mark. Returns
 * the width removed here and what the spaces are to give (px). */
export function materializeOnDemandCompression(
  line: readonly LineItem[],
  overflowPx: number,
  scale: number,
  grid: DocGridCtx | undefined,
  visibleEnd?: OnDemandVisibleEnd,
  overhangs = false,
  spacesPx = 0,
  /** The line's last mark may not hang. */
  endMarkFirst = false,
): Readonly<{ removedPx: number; spacesPx: number }> {
  if (!(overflowPx > 0)) return { removedPx: 0, spacesPx: 0 };
  // The shares the visible line holds: a gap (`end` undefined) or a mark
  // (`end` 0: the blank before the first mark of the segment).
  const shares: Array<{ item: LayoutTextSeg; end?: number; px: number; part: 'endMark' | 'marks' | 'gaps' }> = [];
  const add = (item: LayoutTextSeg, end: number, px: number, endsLine = false): void => {
    if (px > 0) shares.push({ item, end, px, part: endsLine ? 'endMark' : 'marks' });
  };
  let previousText: LayoutTextSeg | undefined;
  for (const item of line) {
    if (!('text' in item)) {
      // Only what follows the last tab lends (isTabBoundary).
      if (isTabBoundary(item)) shares.length = 0;
      previousText = undefined;
      continue;
    }
    if (item.text.length === 0) continue;
    const gap = autoSpaceGapPx(item, scale, previousText !== undefined);
    if (gap > 0) shares.push({ item, px: gap, part: overhangs ? 'gaps' : 'marks' });
    for (const entry of item.punctuationCompressionCapacities ?? []) {
      if (item === visibleEnd?.segment && entry.end > visibleEnd.end) continue;
      const px = capacityPx(item, entry, scale, grid, true);
      const leadingPx = px * (entry.leadingShare ?? 0);
      if (entry.end > 1 || closesLeadingBlank(previousText)) add(item, entry.end - 1, leadingPx);
      add(item, entry.end, px - leadingPx, visibleEnd === undefined && item === line.at(-1)
        && entry.end === item.text.length && !entry.leadingShare);
    }
    if (item === visibleEnd?.segment) break;
    previousText = item;
  }
  const room = { endMark: 0, spaces: spacesPx, marks: 0, gaps: 0 };
  for (const { part, px } of shares) room[part] += part === 'gaps' ? px / 2 : px;
  const given = wordLineOverflowShares(overflowPx, room, endMarkFirst);
  const added = new Map<LayoutTextSeg, Array<{ end: number; adjustmentPt: number }>>();
  let removed = 0;
  for (const entry of shares) {
    const { item, end } = entry;
    const share = given[entry.part] * (entry.part === 'gaps' ? entry.px / 2 : entry.px) / room[entry.part];
    if (!(share > 0)) continue;
    if (end === undefined) {
      item.autoSpaceLeadingPx = autoSpaceLeadingAdvancePx(item, scale) - share;
      item.measuredWidth = (item.measuredWidth ?? 0) - share;
      removed += share;
      continue;
    }
    if (end === 0) {
      item.leadingWordBoundaryPx = (item.leadingWordBoundaryPx ?? 0) - share;
      item.measuredWidth = (item.measuredWidth ?? 0) - share;
      removed += share;
      continue;
    }
    let list = added.get(item);
    if (!list) added.set(item, list = []);
    list.push({ end, adjustmentPt: -share / scale });
  }
  for (const [seg, list] of added) {
    const byEnd = new Map<number, number>();
    for (const entry of [...(seg.punctuationCompressions ?? []), ...list]) {
      byEnd.set(entry.end, (byEnd.get(entry.end) ?? 0) + entry.adjustmentPt);
    }
    seg.punctuationCompressions = Object.freeze([...byEnd.entries()]
      .sort((left, right) => left[0] - right[0])
      .map(([end, adjustmentPt]) => Object.freeze({ end, adjustmentPt })));
    const px = list.reduce((sum, entry) => sum - entry.adjustmentPt * scale, 0);
    seg.measuredWidth = (seg.measuredWidth ?? 0) - px;
    removed += px;
  }
  return { removedPx: removed, spacesPx: given.spaces };
}
