import { remapSourceBoundary } from './source-cursor.js';
import { rubyCellOf } from './ruby-cell.js';
import { createMixedSpaceState } from './mixed-space-fit.js';
import { LineMeasurementAdapter } from './measurement-adapter.js';
import type { KinsokuRules } from '@silurus/ooxml-core';
import { containsSeaScript, seaMixedBreakOffsets } from '@silurus/ooxml-core';
import { type LayoutImageSeg, type LayoutLine, type LayoutMathSeg, type LayoutSeg, type LayoutTabSeg, type LayoutTextSeg, type LineBoundary, type RubyGroup, type WrapLayoutCtx } from './model.js';
import type { BreakClear } from '../types';
import { protectedNoBreakOffsets, slicedTextMetadata } from './advance.js';
import { rebaseSeaBreaks } from './text-runs.js';
import { resolveFitTextSegments } from './segment-builder.js';
import type { LineGapModel } from './line-gaps.js';
import { SegmentQueue, type SegmentQueueCursor } from './segment-queue.js';
import type { LineAdmission } from './line-admission.js';

/** One gap of a line under WORD_LATIN_INTERWORD_XAVG_FLOOR. */
export interface LatinLineGap {
  /** The piece whose trailing U+0020 are the gap. */
  readonly piece: LayoutTextSeg;
  /** How many they are. */
  readonly spaces: number;
  /** Their own advances less their floors. */
  readonly overFloorPx: number;
  /** What they can give up, 0 until the piece that follows it is on the
   * line (their pair narrows the space, WORD_KERNED_SPACE_PAIRS). */
  roomPx: number;
}

let asciiRetractionPattern = /[^ -~]/;
let lastForbiddenAsciiEnds = '';
let spacedStartPattern: RegExp | undefined;
let lastSpacedAsciiStarts = '';

function asciiClass(set: Iterable<number> | undefined): string {
  let members = '';
  for (const cp of set ?? []) {
    if (cp >= 0x20 && cp <= 0x7e && Number.isInteger(cp)) members += `\\x${cp.toString(16).padStart(2, '0')}`;
  }
  return members;
}

/** An ASCII-only pass with no forbidden line-end characters cannot retract.
 * Memoize one pattern by the actual configurable ASCII line-end set (with
 * the set enforced across spaces, WORD_KINSOKU_TABLES). */
function retractionPattern(kinsoku: KinsokuRules): RegExp {
  const forbiddenAsciiEnds = kinsoku.enabled
    ? asciiClass(kinsoku.lineEndForbidden) + asciiClass(kinsoku.spacedLineEndForbidden) : '';
  if (forbiddenAsciiEnds !== lastForbiddenAsciiEnds) {
    asciiRetractionPattern = forbiddenAsciiEnds
      ? new RegExp(`[^ -~]|[${forbiddenAsciiEnds}]`) : /[^ -~]/;
    lastForbiddenAsciiEnds = forbiddenAsciiEnds;
  }
  return asciiRetractionPattern;
}

/** WORD_KINSOKU_TABLES: an ASCII mark that may not begin a line after
 * U+0020 spaces retracts the word before them. Matched against a segment
 * with the previous segment's last code unit before it, so a mark leading
 * its own run is seen too. */
function spacedStartRetractionPattern(kinsoku: KinsokuRules): RegExp | undefined {
  const starts = kinsoku.enabled ? asciiClass(kinsoku.spacedLineStartForbidden) : '';
  if (starts !== lastSpacedAsciiStarts) {
    spacedStartPattern = starts ? new RegExp(` [${starts}]`) : undefined;
    lastSpacedAsciiStarts = starts;
  }
  return spacedStartPattern;
}

/** WORD_KINSOKU_TABLES: a glued member may move the end of its line down
 * with it (retractLeadingKinsoku), whatever characters it holds. Both the
 * requests for that retraction and the pass's admission tracking
 * (`mayRetractLine`) read this one predicate. */
export function gluedMemberMayRetract(
  segment: Pick<LayoutTextSeg, 'joinPrev' | 'hardJoinPrev'>,
  kinsoku: Pick<KinsokuRules, 'enabled' | 'spacedLineStartForbidden'>,
): boolean {
  return kinsoku.enabled && kinsoku.spacedLineStartForbidden !== undefined
    && segment.joinPrev === true && segment.hardJoinPrev !== true;
}

/** Prepare source-anchored break opportunities and the resumable queue.
 * SEA dictionary boundaries, protected ranges, paragraph-final hanging spaces,
 * and fitText allocation are resolved once per pass at the requested scale. */
export function prepareBreakQueue(
  segs: LayoutSeg[],
  startBoundary: LineBoundary | undefined,
  kinsoku: KinsokuRules,
  scale: number,
  measurement: LineMeasurementAdapter,
  /** Pass-wide facts recorded while the source segments are prepared. */
  facts: { languageRanges: boolean; mayRetractLine: boolean },
): LayoutSeg[] {
  startBoundary = startBoundary ? remapSourceBoundary(segs, startBoundary) : undefined;
  const needsRetraction = retractionPattern(kinsoku);
  const spacedStart = spacedStartRetractionPattern(kinsoku);
  facts.mayRetractLine = false;
  let previousUnit = '';
  const sourcedSegs = segs.map((seg, segIndex) => {
    seg.src = { segIndex, charOffset: 0,
      ...(seg.sourceCursorStart !== undefined ? { sourceTextStart: seg.sourceCursorStart } : {}) };
    if ('text' in seg) {
      if (seg.languageRanges !== undefined) facts.languageRanges = true;
      // Without ruby or CJK/SEA content, only a forbidden end or a cluster
      // seam can retract. Slicing printable ASCII cannot introduce either;
      // authored optional hyphens can insert a separately shaped glyph.
      facts.mayRetractLine ||= seg.ruby !== undefined || seg.rubyGroup !== undefined
        || seg.seaBreaks !== undefined || seg.optionalHyphen !== undefined
        || seg.optionalHyphenBreaks !== undefined || needsRetraction.test(seg.text)
        // A protected edge or hard seam retracts an overlong unit to its last
        // unprotected boundary (retractToUnprotectedBoundary).
        || seg.hardJoinPrev === true || seg.noBreakRanges !== undefined
        || (spacedStart !== undefined && spacedStart.test(previousUnit + seg.text))
        // A glued member may pull the line end down with it.
        || gluedMemberMayRetract(seg, kinsoku);
      previousUnit = seg.text.slice(-1);
    }
    // Issue #797 / #960 — attach the SEA (Thai/Lao/Khmer) break offsets ONCE per
    // segment (perf: never per line/char). Only for SEA text; non-SEA segments
    // keep `seaBreaks` absent so their wrap path is byte-identical. The set now
    // UNIONS the dictionary word boundaries (#797) with the no-space SEA↔non-SEA
    // script transitions and, for a mixed CJK+SEA run (a `<w:cs/>` run keeps CJK
    // in the same cs segment), the CJK per-character opportunities — so each
    // script keeps its own break rule inside one contiguous segment (#960). The
    // layout kinsoku set (§17.15.1.58–.60) drops positions that would orphan a
    // forbidden char at a line head/tail, replacing the CJK path's retract.
    if (facts.mayRetractLine && 'text' in seg && containsSeaScript(seg.text)) {
      const protectedOffsets = protectedNoBreakOffsets(seg);
      seg.seaBreaks = seaMixedBreakOffsets(seg.text, { cjk: true, kinsoku }).filter(
        (offset) => !protectedOffsets.has(offset),
      );
    }
    return seg;
  });
  let queue: LayoutSeg[];
  if (!startBoundary) {
    queue = sourcedSegs;
  } else if (startBoundary.segIndex >= sourcedSegs.length) {
    queue = [];
  } else {
    const first = sourcedSegs[startBoundary.segIndex];
    if (startBoundary.charOffset > 0) {
      if (!('text' in first) || startBoundary.charOffset > first.text.length) {
        queue = [];
      } else {
        const text = first.text.slice(startBoundary.charOffset);
        queue = text
          ? [
              {
                ...first,
                text,
                measuredWidth: 0,
                src: { ...startBoundary },
                // A retained resume boundary has already consumed the source
                // seam. Carrying either marker would invent new ownership at
                // the start of this suffix.
                joinPrev: undefined,
                hardJoinPrev: undefined,
                ...slicedTextMetadata(first, startBoundary.charOffset, first.text.length),
                // Rebase the SEA break offsets onto the resumed (sliced) text so
                // a paginated Thai paragraph still breaks at word boundaries.
                seaBreaks: rebaseSeaBreaks(first.seaBreaks, startBoundary.charOffset),
              },
              ...sourcedSegs.slice(startBoundary.segIndex + 1),
            ]
          : sourcedSegs.slice(startBoundary.segIndex + 1);
      }
    } else {
      queue = sourcedSegs.slice(startBoundary.segIndex);
    }
  }

  // WORD_RUBY_ALIGN_PLACEMENT: every ruby piece has its cell. buildSegments
  // forms the cells; a ruby segment given to the breaker without one is a
  // cell of its own.
  let hasRuby = false;
  for (const segment of queue) {
    if (!('text' in segment)) continue;
    if (segment.ruby && !segment.rubyGroup) {
      segment.rubyGroup = { ruby: segment.ruby, pieces: [segment] };
      segment.rubyPieceIndex = 0;
    }
    if (segment.rubyGroup) hasRuby = true;
    // The same source segments can be prepared again for a different suffix.
    if (segment.placedUnit !== undefined || segment.placedUnitIndex !== undefined) {
      segment.placedUnit = undefined;
      segment.placedUnitIndex = undefined;
    }
  }

  // Mark the paragraph-final U+3000 suffix once. A backwards pass avoids the
  // O(N²) suffix rescans that would result from queue.every/reduce per segment.
  let paragraphFinalIdeographicSpaceCount = 0;
  let paragraphFinalIdeographicSpaceTailStartIndex = -1;
  const markedParagraphFinalTail: Array<
    Readonly<{
      index: number;
      segment: LayoutTextSeg;
    }>
  > = [];
  for (let index = queue.length - 1; index >= 0; index -= 1) {
    const candidate = queue[index];
    if (!candidate || !('text' in candidate) || candidate.text.length === 0) break;
    // `fitText` (§17.3.2.14) and tate-chu-yoko (§17.3.2.10) are indivisible
    // layout cells. Ruby owns one base/guide pair. Paragraph-final whitespace
    // may affect how those cells measure, but must never split or clone them.
    if (
      candidate.fitTextRegionIndex !== undefined ||
      candidate.tateChuYoko === true ||
      rubyCellOf(candidate) !== undefined
    ) {
      // buildSegments can split an atomic source run before its U+3000 tail
      // (ruby is retained only on the first emitted segment). Undo any markers
      // already assigned to trailing pieces from that same authored run.
      if (candidate.sourceRunIndex !== undefined) {
        for (
          let markedIndex = markedParagraphFinalTail.length - 1;
          markedIndex >= 0;
          markedIndex -= 1
        ) {
          const marked = markedParagraphFinalTail[markedIndex];
          if (marked.segment.sourceRunIndex !== candidate.sourceRunIndex) continue;
          marked.segment.paragraphFinalIdeographicSpaceTail = undefined;
          marked.segment.paragraphFinalIdeographicSpaceLocalCount = undefined;
          marked.segment.paragraphFinalIdeographicSpaceCount = undefined;
          marked.segment.paragraphFinalIdeographicSpaceTailStart = undefined;
          markedParagraphFinalTail.splice(markedIndex, 1);
        }
        paragraphFinalIdeographicSpaceTailStartIndex = markedParagraphFinalTail.at(-1)?.index ?? -1;
      }
      break;
    }
    const trailingSpaces = /^\u3000+$/u.test(candidate.text);
    const visibleWithTrailingSpaces = /[^\u3000]\u3000+$/u.test(candidate.text);
    if (!trailingSpaces && !visibleWithTrailingSpaces) break;
    const localTrailingCount = trailingSpaces
      ? [...candidate.text].length
      : [...candidate.text].reverse().findIndex((character) => character !== '\u3000');
    paragraphFinalIdeographicSpaceCount += localTrailingCount;
    candidate.paragraphFinalIdeographicSpaceTail = true;
    candidate.paragraphFinalIdeographicSpaceLocalCount = localTrailingCount;
    candidate.paragraphFinalIdeographicSpaceCount = paragraphFinalIdeographicSpaceCount;
    paragraphFinalIdeographicSpaceTailStartIndex = index;
    markedParagraphFinalTail.push({ index, segment: candidate });
    if (visibleWithTrailingSpaces) break;
  }
  if (paragraphFinalIdeographicSpaceTailStartIndex >= 0) {
    const start = queue[paragraphFinalIdeographicSpaceTailStartIndex];
    if (start && 'text' in start) start.paragraphFinalIdeographicSpaceTailStart = true;
  }

  // Resolve §17.3.2.14 from RAW natural advances at this exact layout scale.
  // The resulting per-gap is folded into segAdvanceWidth below, so the line
  // breaker and paint pen use one width authority. Cached w:spacing is ignored.
  // #1014 — the natural width includes the vo=Tr ink deficit so the resolved gap
  // (target − natural)/n, plus the ink-grown cell the paint draws, still sums to
  // the fitText target (measure == paint); 0 for non-under-reporting runs.
  resolveFitTextSegments(
    queue.filter((seg): seg is LayoutTextSeg => 'text' in seg),
    scale,
    (segment) =>
      measurement.measureSegment(segment).width +
      measurement.verticalInkExtra(segment, segment.text),
  );

  if (hasRuby) prepareRubyUnits(queue);
  return queue;
}

function prepareRubyUnits(queue: readonly LayoutSeg[]): void {
  // WORD_RUBY_ALIGN_PLACEMENT: each pass owns its ruby groups, over the
  // segments it measures (fitText allocation above included), so a ruby
  // cell is computed once per pass at this scale.
  const rubyPieces = new Map<RubyGroup, LayoutTextSeg[]>();
  for (const segment of queue) {
    const cell = 'text' in segment ? rubyCellOf(segment) : undefined;
    if (!cell) continue;
    const pieces = rubyPieces.get(cell) ?? [];
    pieces.push(segment as LayoutTextSeg);
    rubyPieces.set(cell, pieces);
  }
  for (const [source, pieces] of rubyPieces) {
    const group: RubyGroup = { ...source, pieces, cell: undefined };
    pieces.forEach((piece, index) => {
      piece.rubyGroup = group;
      piece.rubyPieceIndex = index;
    });
  }

  // The units placed whole (placedUnitOf): consecutive text segments chained
  // by a shared ruby cell or a shared fitText region, when the chain holds a
  // ruby cell.
  let chain: LayoutTextSeg[] = [];
  let cells = new Set<RubyGroup>();
  let regions = new Set<number>();
  const close = () => {
    const members = chain;
    if (cells.size > 0) {
      const unit = { members };
      members.forEach((member, index) => {
        member.placedUnit = unit;
        member.placedUnitIndex = index;
      });
    }
    chain = [];
    cells = new Set();
    regions = new Set();
  };
  for (const segment of queue) {
    if (!('text' in segment)) {
      close();
      continue;
    }
    const cell = rubyCellOf(segment);
    const region = segment.fitTextRegionIndex;
    if (chain.length > 0 && !((cell && cells.has(cell)) || (region !== undefined && regions.has(region)))) close();
    if (!cell && region === undefined) continue;
    chain.push(segment);
    if (cell) cells.add(cell);
    if (region !== undefined) regions.add(region);
  }
  close();
}


export type SnapBlockState = {
    kind: 'latin' | 'complexScript';
    first: LayoutTextSeg;
    last: LayoutTextSeg;
    naturalWidthPx: number;
    allocatedWidthPx: number;
  };


/** A window accepted for one line fragment. `solverWidth` is the width the
 * float solver compared with the requirement (before hanging-indent restore). */
export interface GapWindow {
  readonly topY: number;
  readonly xOffset: number;
  readonly maxWidth: number;
  readonly solverWidth: number;
}

/** WORD_FLOAT_GAP_FLOW admission as a placement transaction (#1670).
 * A fragment narrowed by an exclusion is filled by ordinary placement; if
 * placement would need a forced break or overflow at the fragment head, the
 * fragment rolls back and the next gap is searched with a strictly larger
 * requirement. Admission and placement therefore share one implementation. */
/** An anchor character (a floating object's inline anchor) or a
 * paragraph-mark metric placeholder: it has no advance and no ink, and moves
 * with the unit that follows it. */
export function isInklessLineItem(item: LayoutSeg): boolean {
  return ('text' in item && item.metricOnly === true) || ('imagePath' in item && Boolean(item.anchor));
}

export interface GapTransaction {
  /** Continuation origin while this physical line may still take a later
   *  gap. */
  cursor: { topY: number; left: number; right: number } | null;
  /** Top requested for a new physical line (solver searches downward from it). */
  requestTopY: number;
  /** Width the next gap must offer, in solver units (incl. positive first-line indent). */
  requirement: number;
  window: GapWindow | null;
  narrowed: boolean;
  /** The fragment's line-end edge (reading order) is an exclusion, not the
   * paragraph edge: §17.3.1.21 hanging punctuation may not cross it. */
  endsAtExclusion: boolean;
  snapshot: Readonly<{
    scalars: Readonly<Record<string, unknown>>;
    snapBlock: unknown;
    linesLength: number;
    queue: SegmentQueueCursor;
  }> | null;
  /** Complete units precede a forced unit: end the fragment before this source. */
  stopBefore: LineBoundary | null;
  /** WORD_KASHIDA_LINE_FIT: requirement of a window reaching the band's far
   * edge, when it differs from `requirement` (an interior window's). */
  farEdgeRequirement?: number;
  /** WORD_NUMBERED_FIRST_LINE_GAP_FIT: the rejected head unit of a numbered
   * first line, which every candidate window must hold after the marker body
   * that window resolves. */
  numberingHead?: number;
  /** WORD_NUMBERED_FIRST_LINE_GAP_FIT: `numberingHead` in a window that may
   * hang its trailing overflow punctuation (one not ending at an exclusion). */
  numberingHangingHead?: number;
  /** The rejected head is an object: WORD_SQUARE_WRAP_GAP breaks words only,
   * so the line keeps asking for a window that holds it. */
  objectHead?: true;
  /** The clear of the previous line's break (§17.3.3.1 `w:clear`): only a
   * window whose cleared side(s) are free admits this line, which is then
   * float-conditioned. */
  clear?: BreakClear;
}

export function createLineBreakerState(maxWidth: number, wrapCtx?: WrapLayoutCtx) {
  return {
    lines: [] as LayoutLine[],
    /** First-line body indent once a float moved a numbered first line's
     * leading edge (WrapLayoutCtx.numberingFirstLine); else the pass input. */
    firstIndentOverride: undefined as number | undefined,
    numberingFirstLine: undefined as LayoutLine['numberingFirstLine'],
    currentLine: [] as (LayoutTextSeg | LayoutImageSeg | LayoutMathSeg | LayoutTabSeg)[],
    currentWidth: 0,
    justifiedGapModel: undefined as LineGapModel | undefined,
    justifiedCompressionPx: 0,
    /** WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND overflow the current line
     * was admitted with (px); its marks take it when the line closes. */
    punctuationCompressionPx: 0,
    /** Whether the paragraph has met a segment with on-demand capacities. */
    punctuationMarksSeen: false,
    /** WORD_LINE_END_PUNCTUATION_OVERHANG governs the paragraph's marks. */
    punctuationOverhangs: false,
    justifiedUnitEnd: undefined as LayoutSeg | undefined,
    /** No item so far keeps the line's U+0020 from narrowing. */
    latinLineEligible: true,
    latinLineGaps: [] as LatinLineGap[],
    /** The first of `latinLineGaps` after the line's last tab. */
    latinFirstGap: 0,
    /** Sum of their `roomPx` from `latinFirstGap` on. */
    latinLineRoomPx: 0,
    /** WORD_COMPRESSED_SPACE_LINE_FIT state of the current line. */
    mixedSpace: createMixedSpaceState(),
    /** Some segment of the paragraph carries the rule's eligibility; when
     * false the projection does no work at all. */
    mixedSpaceEnabled: false,
    /** Some segment of the paragraph crosses §17.3.2.20 language ranges
     * (LayoutTextSeg.languageRanges); when false a closed line is never
     * examined for language stretches (language-parts.ts). */
    languageRanges: false,
    /** Compression `currentWidth` already carries, and the number of leading
     * gaps that share it once the line is materialized. */
    latinAppliedPx: 0,
    latinAppliedGapCount: 0,
    snapBlock: null as SnapBlockState | null,
    physicalLineIndex: 0,
    positionReferencePt: undefined as number | null | undefined,
    fragmentCursor: null as { topY: number; left: number; right: number } | null,
    /** Pass-local admission transaction of the line fragment being filled. */
    gapTransaction: null as GapTransaction | null,
    /** Queue item taken by the iterator and not yet committed or re-queued. */
    inHand: undefined as LayoutSeg | undefined,
    lineHeight: 0,
    /** The line's extents are those of floating objects' anchors only
     * (WORD_ANCHOR_LINE_HEIGHT). */
    lineAnchorMetrics: false,
    /** The line's extents are those of its tabs only
     * (WORD_TAB_BESIDE_TEXT_LINE_HEIGHT). */
    lineTabMetrics: false,
    /** Largest size (px) of the ideographic spaces that alone make the line's
     * extents, else 0 (WORD_IDEOGRAPHIC_SPACE_LINE_HEIGHT). */
    lineIdeographicSpacePx: 0,
    /** Largest size (px) of the line's other text. */
    lineTextPx: 0,
    lineAscent: 0,
    lineDescent: 0,
    /** Largest descent of the line's items before the zero floor (a vertical
     * run moved by w:position may reach past the axis). */
    lineSignedDescent: Number.NEGATIVE_INFINITY,
    lineSignedAscent: Number.NEGATIVE_INFINITY,
    /** The box of the line's items without their w:position. */
    lineUnmovedAscent: 0,
    lineUnmovedDescent: 0,
    lineIntendedSingle: 0,
    lineHasInlinePicture: false,
    linePictureMarkSingle: 0,
    lineObjectBaselineMinimum: 0,
    lineObjectAdvanceMinimum: 0,
    lineGridCountSingle: 0,
    lineLatinGridCountSingle: 0,
    lineVisibleAscent: 0,
    lineVisibleDescent: 0,
    lineVisibleIntendedSingle: 0,
    lineHasVisibleMetrics: false,
    /** A float narrowed, offset or moved down the current physical line. */
    lineWrapAffected: false,
    /** §17.3.3.1 `w:clear` of the manual break whose line is being flushed. */
    breakClear: undefined as BreakClear | undefined,
    /** A clearing break moved the next line's top below floating objects. */
    /** The clear a closed line's break hands to the next line's window
     *  search (classifyClearBreak → nextLine). */
    pendingClear: undefined as BreakClear | undefined,
    /** A clear's line search stopped at the usable block end (pageH): the
     *  line placed there does not fit the region, so pagination resumes the
     *  text from that line in the next one. The rest of this measurement is
     *  discarded and makes no further float queries. */
    regionExhausted: false,
    /** Picture-bullet marker metric admitted to the current line (pt, px). */
    lineMarkerHeight: 0,
    lineMarkerAscent: 0,
    isFirst: true,
    /** Width an end- or centre-aligned list label starts before its position
     * on the current line (px). */
    lineLabelShiftPx: 0,
    /** WORD_TOP_LINE_PUNCTUATION_COMPRESSION: the leading half cell of the
     *  opening mark that starts this line (px); the line has that much more
     *  room and starts that much earlier. */
    lineStartCompressionPx: 0,
    /** The current line holds an item that is not inkless for the
     *  line-start decision (isTopLineInkless). */
    lineHasInk: false,
    lineMaxWidth: maxWidth,
    lineXOffset: 0,
    /** Absolute physical edges of the wrap window the current line fragment
     *  was placed in (undefined while no float window was solved). Unlike
     *  lineXOffset/lineMaxWidth they carry no first-line indent adjustment. */
    lineWindowLeftPt: undefined as number | undefined,
    /** Absolute band the current physical line was placed on (a hanging
     *  first line's included), kept across its fragments. */
    lineBandLeftPt: undefined as number | undefined,
    lineBandRightPt: undefined as number | undefined,
    lineWindowRightPt: undefined as number | undefined,
    /** Exclusion-free width past the paragraph's trailing indent, up to the
     *  text margin, that an aligned tab cell on this line may allocate. */
    lineMarginExtension: 0,
    /** WORD_TAB_STOP_PAST_LINE_END: the room a stop at or past the end of
     *  this line gives the rest of the line. */
    lineTabExtension: 0,
    currentLineTopY: wrapCtx?.startPageY ?? 0,
    lineHasRuby: false,
    lineEastAsian: false,
    queue: new SegmentQueue(),
    trailingBreakFontSize: null as number | null,
    /** `runCharacter` of the break that closes the line in hand. */
    breakCharacter: undefined as (() => LayoutTextSeg) | undefined,
    /** One record per item of `currentLine` (line-admission.ts): what each
     * admission changed, so that any suffix of the line can be taken back
     * with the line's extents recomputed. */
    admissions: [] as LineAdmission[],
    mayRetractLine: true,
    /** §17.3.1.16: the length of `currentLine` when a retraction search last
     * found no legal boundary in it; later searches stop there. */
    kinsokuBlockedLength: 0,
    /** The same for the break-opportunity search across spaces
     * (WORD_KINSOKU_TABLES, kinsoku.ts). */
    spacedKinsokuBlockedLength: 0,
    /** The same for the search for an unprotected boundary
     * (retractToUnprotectedBoundary, kinsoku.ts). */
    unprotectedBlockedLength: 0,
  };
}
