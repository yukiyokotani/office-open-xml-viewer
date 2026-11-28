import { advanceLineBoundary, remapSourceBoundary } from './source-cursor.js';
import { createMixedSpaceState } from './mixed-space-fit.js';
import { LineMeasurementAdapter } from './measurement-adapter.js';
import type { KinsokuRules } from '@silurus/ooxml-core';
import { containsSeaScript, seaMixedBreakOffsets } from '@silurus/ooxml-core';
import { type LayoutImageSeg, type LayoutLine, type LayoutMathSeg, type LayoutSeg, type LayoutTabSeg, type LayoutTextSeg, type LineBoundary, type WrapLayoutCtx } from './model.js';
import { protectedNoBreakOffsets, RESET_SLICED_TEXT_MEASUREMENT, slicedTextMetadata } from './advance.js';
import { rebaseSeaBreaks } from './text-runs.js';
import { resolveFitTextSegments } from './segment-builder.js';
import type { LineGapModel } from './line-gaps.js';
import { SegmentQueue, type SegmentQueueCursor } from './segment-queue.js';

/** Prepare source-anchored break opportunities and the resumable queue.
 * SEA dictionary boundaries, protected ranges, paragraph-final hanging spaces,
 * and fitText allocation are resolved once per pass at the requested scale. */
export function prepareBreakQueue(
  segs: LayoutSeg[],
  startBoundary: LineBoundary | undefined,
  kinsoku: KinsokuRules,
  scale: number,
  measurement: LineMeasurementAdapter,
): LayoutSeg[] {
  startBoundary = startBoundary ? remapSourceBoundary(segs, startBoundary) : undefined;
  const sourcedSegs = segs.map((seg, segIndex) => {
    seg.src = { segIndex, charOffset: 0,
      ...(seg.sourceCursorStart !== undefined ? { sourceTextStart: seg.sourceCursorStart } : {}) };
    // Issue #797 / #960 — attach the SEA (Thai/Lao/Khmer) break offsets ONCE per
    // segment (perf: never per line/char). Only for SEA text; non-SEA segments
    // keep `seaBreaks` absent so their wrap path is byte-identical. The set now
    // UNIONS the dictionary word boundaries (#797) with the no-space SEA↔non-SEA
    // script transitions and, for a mixed CJK+SEA run (a `<w:cs/>` run keeps CJK
    // in the same cs segment), the CJK per-character opportunities — so each
    // script keeps its own break rule inside one contiguous segment (#960). The
    // layout kinsoku set (§17.15.1.58–.60) drops positions that would orphan a
    // forbidden char at a line head/tail, replacing the CJK path's retract.
    if ('text' in seg && containsSeaScript(seg.text)) {
      const protectedOffsets = protectedNoBreakOffsets(seg);
      seg.seaBreaks = seaMixedBreakOffsets(seg.text, { cjk: true, kinsoku }).filter(
        (offset) => !protectedOffsets.has(offset),
      );
    }
    return seg;
  });
  const languageSeams = projectLanguageSeamBreaks(sourcedSegs, kinsoku);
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

  if (languageSeams) queue = queue.flatMap((seg) => languageSeamQueueItems(seg, languageSeams));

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
      candidate.ruby !== undefined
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

  return queue;
}


/** How the break queue treats one segment of a language-seam chain: whether
 * its leading language seam is glued (no break opportunity of the contiguous
 * text), and the segment-local offsets it is cut at (see
 * {@link projectLanguageSeamBreaks}). */
interface LanguageSeamSegment {
  readonly glued: boolean;
  readonly cuts: readonly number[];
}

/**
 * Dictionary (UAX #14 SA: Thai, Lao, Khmer, Myanmar) break opportunities
 * across §17.3.2.20 language seams.
 *
 * The builder cuts a piece of contiguous text where its languages change
 * (LayoutTextSeg.languageSeamPrev), but a language is no line-break fact: the
 * text must break exactly where the same text without the seam breaks. A
 * chain of segments joined by such seams that holds SEA text therefore takes
 * its offsets ({@link seaMixedBreakOffsets}, with the CJK and kinsoku
 * handling of a single segment) from the joined text, never segment by
 * segment, and each member's `seaBreaks` is that set projected onto it. A
 * seam that is not in the set is glued. Because the breaker fits a SEA
 * segment by its own offsets alone, a member glued to a neighbour is also cut
 * at its interior offset nearest each glued seam, so the glued unit holds
 * exactly the text between two opportunities of the joined text and moves as
 * one word.
 *
 * Mutates only `seaBreaks` (recomputed every pass, as for every SEA segment);
 * glue and cuts are returned for the queue items, as `kinsoku` differs
 * between passes. Undefined when no chain holds SEA text (always, in a
 * document without languages).
 */
function projectLanguageSeamBreaks(
  segs: readonly LayoutSeg[],
  kinsoku: KinsokuRules,
): ReadonlyMap<number, LanguageSeamSegment> | undefined {
  let decisions: Map<number, LanguageSeamSegment> | undefined;
  const continues = (index: number) => {
    const seg = segs[index];
    return seg !== undefined && 'text' in seg && seg.languageSeamPrev === true && 'text' in segs[index - 1]!;
  };
  for (let start = 0; start < segs.length; start += 1) {
    // A segment that no language seam continues is no chain: untagged text
    // stops here, segment by segment.
    if (!continues(start + 1)) continue;
    let end = start + 2;
    while (continues(end)) end += 1;
    const chain = segs.slice(start, end) as LayoutTextSeg[];
    const first = start;
    start = end - 1;
    const text = chain.map((segment) => segment.text).join('');
    if (!containsSeaScript(text)) continue;
    const protectedOffsets = new Set<number>();
    const starts: number[] = [];
    let origin = 0;
    for (const segment of chain) {
      starts.push(origin);
      for (const offset of protectedNoBreakOffsets(segment)) protectedOffsets.add(origin + offset);
      if (segment.hardJoinPrev === true) protectedOffsets.add(origin);
      origin += segment.text.length;
    }
    const offsets = seaMixedBreakOffsets(text, { cjk: true, kinsoku })
      .filter((offset) => !protectedOffsets.has(offset));
    const opportunities = new Set(offsets);
    const glued = starts.map((offset, index) => index > 0 && !opportunities.has(offset));
    origin = 0;
    for (const [index, segment] of chain.entries()) {
      const length = segment.text.length;
      const local = offsets.filter((offset) => offset > origin && offset < origin + length)
        .map((offset) => offset - origin);
      segment.seaBreaks = local;
      const cuts = new Set<number>();
      if (glued[index] && local.length > 0) cuts.add(local[0]!);
      if (glued[index + 1] && local.length > 0) cuts.add(local.at(-1)!);
      (decisions ??= new Map()).set(first + index, Object.freeze({
        glued: glued[index]!, cuts: Object.freeze([...cuts].sort((a, b) => a - b)),
      }));
      origin += length;
    }
  }
  return decisions;
}

/** Queue items of `seg` under its {@link LanguageSeamSegment}: glued at its
 * leading seam unless it resumes inside the segment, and cut into slices at
 * the decision's offsets (as the breaker slices a wrapped segment). */
function languageSeamQueueItems(
  seg: LayoutSeg,
  decisions: ReadonlyMap<number, LanguageSeamSegment>,
): LayoutSeg[] {
  const decision = seg.src ? decisions.get(seg.src.segIndex) : undefined;
  if (!decision || !('text' in seg) || !seg.src) return [seg];
  const resumed = seg.src.charOffset;
  const head: LayoutTextSeg = decision.glued && resumed === 0 && seg.joinPrev !== true
    ? { ...seg, joinPrev: true } : seg;
  const cuts = decision.cuts.filter((cut) => cut > resumed && cut - resumed < seg.text.length)
    .map((cut) => cut - resumed);
  if (cuts.length === 0) return [head];
  const bounds = [0, ...cuts, seg.text.length];
  return bounds.slice(0, -1).map((from, index) => {
    const to = bounds[index + 1]!;
    return {
      ...head,
      ...RESET_SLICED_TEXT_MEASUREMENT,
      text: seg.text.slice(from, to),
      measuredWidth: 0,
      ...slicedTextMetadata(seg, from, to),
      seaBreaks: seg.seaBreaks?.filter((offset) => offset > from && offset < to).map((offset) => offset - from),
      ...(from > 0 ? {
        src: advanceLineBoundary(seg.src!, from),
        // A cut is an opportunity of the joined text: nothing joins it.
        joinPrev: undefined, hardJoinPrev: undefined, explicitBreakBefore: undefined,
        languageSeamPrev: undefined,
      } : {}),
    };
  });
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
  /** Continuation origin while this physical line may still take a later gap. */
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
    justifiedUnitEnd: undefined as LayoutSeg | undefined,
    latinLineFace: undefined as LayoutTextSeg | undefined,
    latinLineHomogeneous: true,
    latinLineGaps: [] as LayoutTextSeg[],
    /** WORD_COMPRESSED_SPACE_LINE_FIT state of the current line. */
    mixedSpace: createMixedSpaceState(),
    /** Some segment of the paragraph carries the rule's eligibility; when
     * false the projection does no work at all. */
    mixedSpaceEnabled: false,
    latinUniformGapCapacity: undefined as number | undefined,
    latinAppliedGapCount: 0,
    latinAppliedPerGap: 0,
    snapBlock: null as SnapBlockState | null,
    physicalLineIndex: 0,
    positionReferencePt: undefined as number | null | undefined,
    firstPositioned: undefined as LayoutTextSeg | undefined,
    uniformPositionEligible: true,
    fragmentCursor: null as { topY: number; left: number; right: number } | null,
    /** Pass-local admission transaction of the line fragment being filled. */
    gapTransaction: null as GapTransaction | null,
    /** Queue item taken by the iterator and not yet committed or re-queued. */
    inHand: undefined as LayoutSeg | undefined,
    lineHeight: 0,
    lineAscent: 0,
    lineDescent: 0,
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
    /** Picture-bullet marker metric admitted to the current line (pt, px). */
    lineMarkerHeight: 0,
    lineMarkerAscent: 0,
    isFirst: true,
    /** Width an end- or centre-aligned list label starts before its position
     * on the current line (px). */
    lineLabelShiftPx: 0,
    lineMaxWidth: maxWidth,
    lineXOffset: 0,
    /** Exclusion-free width past the paragraph's trailing indent, up to the
     *  text margin, that an aligned tab cell on this line may allocate. */
    lineMarginExtension: 0,
    currentLineTopY: wrapCtx?.startPageY ?? 0,
    lineHasRuby: false,
    lineEastAsian: false,
    queue: new SegmentQueue(),
    trailingBreakFontSize: null as number | null,
  };
}
