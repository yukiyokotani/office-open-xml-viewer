import { candidateUnitIsSingleton } from './line-gaps.js';
import { topLineAllowance, topLineAllowanceAvailable } from './top-line-punctuation.js';
import { advanceLineBoundary } from './source-cursor.js';
import { segmentPunctuationRange } from './language-parts.js';
import { gluedMemberMayRetract, isInklessLineItem } from './break-queue.js';
import { placedUnitOf } from './ruby-cell.js';
import { holdsUnreadText, requeueWiderWindow, unreadFollowingCharacter, wholeOverlongRest, WINDOW_LINES, windowOverlongText } from './overlong-window.js';
import { type LineStartPiece, type UnitText, lineClusterContinuation, perLanguageTables, queueRetraction, seamLeadForbidden, spacedKinsokuEdges, textBreakForbidden } from './kinsoku.js';
import { lineEndSpaceCharged, lineTrailingSpaceSuffixWidth, measureFitTextUnit, measureJoinedTextUnit } from './atomic-units.js';
import { placeOptionalHyphenPrefix, rtlLineEndSpaceInside } from './optional-hyphens.js';
import {
  DEFAULT_KINSOKU_RULES,
  kinsokuAdjustedSplit,
  isGraphemeFillText,
  isDictionarySeaText,
  fitSeaWordPrefix,
  graphemeClusterOffsets,
  isCjkBreakChar,
  SYNTHETIC_ASCENT_EM,
  type KinsokuRules,
  SYNTHETIC_DESCENT_EM,
} from '@silurus/ooxml-core';
import { EAST_ASIAN_RE, LIST_LABEL_PICTURE_INSET_PT } from '../layout/text.js';
import {
  wordCjkClosingMarkHangRefused,
  wordInlineObjectPositionedExtentPx,
  wordIsOverflowPunctuation,
  wordLatinLineEndMarkStaysInside,
  lastCharacterOf,
  wordIdeographicSpaceLineEndAllowanceCount,
  wordVisiblePrefixFitWidthPx,
} from '../layout/line-compatibility.js';
import {
  type LayoutImageSeg,
  type LayoutMathSeg,
  type LayoutSeg,
  type LayoutTabSeg,
  type LayoutTextSeg,
  type LineBoundary,
} from './model.js';
import {
  RESET_SLICED_TEXT_MEASUREMENT,
  charScaleFactor,
  charSpacingDeltaPx,
  canBisectPrefixFit,
  leadingAutoSpacePx,
  legalTextSplitAtOrBefore,
  protectedNoBreakOffsets,
  segAdvanceWidth,
  segmentCharacterGridDeltaPx,
  slicedTextMetadata,
  snapToCharsClass,
} from './advance.js';
import { createBidiTabCellResolver, bidiTabFrame, nextLineTabStop, positionalTabTarget, tabAlignmentRole, wordTabGlueUnit } from './tabs.js';
import { wordJustifiedPunctuationCompressionAdmits, wordPositionalTabReferenceBox } from '../layout/line-compatibility.js';
import { buildFont } from './font-routes.js';
import {
  mixedCandidateMayShrink,
  mixedLineHasVisibleText,
  type MixedSpaceCandidate,
} from './mixed-space-fit.js';
import {
  extendThroughTrailingIdeographicSpaces,
  hasCJKBreakOpportunity,
  breaksBetweenCharacters,
  isWordGlueCodeUnit,
  rebaseSeaBreaks,
} from './text-runs.js';
import { LINE_FIT_EPSILON_PX, fitCJKPrefix, fitsLineWidth, hasEastAsianVisiblePredecessor } from './fit-search.js';
import { isTabBoundary, onDemandCandidateCellPx, onDemandLineFacts, onDemandPrefixFacts, settledCompressionPx, trailingLatinWordStart } from './punctuation-on-demand.js';
import { LineGapRejection, fitJustifiedCompression, isListLabelItem, justifiedCompressionApplies, justifiedPrefixCompression, kernedSpacePairAdvance, lineEndCharacter, lineEndsWithText, lineFitReduced, lineFitWidth, type PassOperationState } from './pass-operations.js';

/** The iterator reads only its declared slice of the explicit pass state. */
export type BreakOpportunityIteratorContext = Pick<
  PassOperationState,
  | 'reservePrefixWork'
  | 'breakerState'
  | 'flush'
  | 'baseRtl'
  | 'addToLine'
  | 'admitLineMetric'
  | 'scale'
  | 'firstIndent'
  | 'tabOriginPx'
  | 'maxWidth'
  | 'wrapCtx'
  | 'marginRightPx'
  | 'tabFollowWidth'
  | 'measureText'
  | 'verticalInkExtra'
  | 'characterGrid'
  | 'tabStops'
  | 'defaultTabPt'
  | 'tabFollowingMetrics'
  | 'bidiCustomStopsPx'
  | 'bidiOrdering'
  | 'bidiIntervalPx'
  | 'decimalAlignmentPoint'
  | 'availW'
  | 'setMeasureFont'
  | 'fontFamilyClasses'
  | 'measurement'
  | 'textSegmentBox'
  | 'prospectiveSnapAdvance'
  | 'prospectiveCellAdvance'
  | 'segNaturalAdvance'
  | 'materializeLatinSpaceCompression'
  | 'segAdvance'
  | 'strAdvance'
  | 'justifiedCompression'
  | 'justifiedCompressionAdmissionOnly'
  | 'lineFit'
  | 'isJustified'
  | 'stretchLastLine'
  | 'widthPolicy'
  | 'overflowPunct'
  | 'cjkClosingMarkHang'
  | 'sameLatinSpaceFace'
  | 'fitsMeasuredWidth'
  | 'fitHomogeneousLatinSpaces'
  | 'mixedSpaceRequirement'
  | 'markMixedSpacesCompressed'
  | 'appendQueuedIdeographicSpaceSegment'
  | 'emergencyTextSplit'
  | 'effectiveFontPx'
  | 'ctx'
  | 'verticalGlyphMeasurement'
  | 'kinsoku'
  | 'lineEdgeRules'
  | 'strNaturalAdvance'
  | 'retractCurrentLineForLeadingKinsoku'
  | 'retractToUnprotectedBoundary'
  | 'retractToDictionaryBreak'
  | 'retractLineEndForbidden'
  | 'keepLeadingKinsokuWithCurrentLine'
  | 'explicitTextSplit'
  | 'queueEmergencyTail'
  | 'forcedPlacement'
  | 'minimalLegalTextWidth'
  | 'minimalLegalText'
>;

/** Transaction hooks for WORD_FLOAT_GAP_FLOW admission (#1670). */
export interface GapTransactionHooks {
  readonly captureGapSnapshot: () => void;
  readonly rejectGap: (rejection: LineGapRejection) => void;
}

function sameBoundary(left: LineBoundary | undefined, right: LineBoundary): boolean {
  return left !== undefined && left.segIndex === right.segIndex && left.charOffset === right.charOffset;
}

/** Index in the current line where the joined unit ending at its last item
 * starts: source seams marked `joinPrev` permit no line boundary. */
function joinedUnitStart(line: readonly LayoutSeg[]): number {
  let index = line.length - 1;
  while (index > 0) {
    const item = line[index]!;
    if (!('text' in item) || !item.joinPrev) break;
    index -= 1;
  }
  return Math.max(0, index);
}

/** The single rollback predicate of a narrowed gap: the head unit's placed
 * advance (from the line start, joined followers included, collapsible
 * U+0020 suffix excluded unless lineEndSpaceCharged) exceeds the fragment. */
/** The head a member led by a kinsoku mark keeps on its line: its first
 * grapheme and every following grapheme no break may precede, being a mark
 * that may not begin a line either (seamLeadForbidden) or behind a
 * protected edge (a glue character, an authored noBreakHyphen). */
function forbiddenHead(segment: LayoutTextSeg, kinsoku: KinsokuRules): string {
  const { text } = segment;
  const bounds = [...graphemeClusterOffsets(text).filter((offset) => offset > 0), text.length];
  const protectedOffsets = protectedNoBreakOffsets(segment);
  let index = 0;
  while (bounds[index]! < text.length && (protectedOffsets.has(bounds[index]!)
    || seamLeadForbidden(text.codePointAt(bounds[index]!)!, kinsoku))) index += 1;
  return text.slice(0, bounds[index]);
}

/** FORMATTING_SEAM_NO_BREAK: where on `line` the in-run piece begins that
 * the formatting slice `segment` goes on with (`head`, with the advance of
 * the line from there), or undefined: a piece that began on an earlier line
 * goes on here as the rest of a cut, which is ordinary text. Kept per line
 * and extended by the slices placed since, so a piece that runs past the
 * line end slice after slice is read once. */
const pieceHeads = new WeakMap<readonly LayoutSeg[], { head: number; count: number; last: LayoutSeg; advance: number }>();
function pieceHeadOnLine(line: readonly LayoutSeg[], segment: LayoutTextSeg): { head: number; advance: number } | undefined {
  if (segment.continuesPiece !== true || line.length === 0) return undefined;
  const known = pieceHeads.get(line);
  let head = line.length;
  let advance = 0;
  for (;;) {
    if (known !== undefined && head === known.count && line[head - 1] === known.last) {
      head = known.head;
      advance += known.advance;
      break;
    }
    head -= 1;
    const item = line[head];
    if (item === undefined || !('text' in item)) return undefined;
    advance += item.measuredWidth ?? 0;
    if (item.continuesPiece !== true) break;
  }
  pieceHeads.set(line, { head, count: line.length, last: line.at(-1)!, advance });
  return { head, advance };
}

/** FORMATTING_SEAM_NO_BREAK: the advance of a segment of advance `width`
 * with the queued formatting slices that go on with its piece, read until
 * it passes `limit`. */
function pieceAdvance(context: BreakOpportunityIteratorContext, width: number, limit: number): number {
  for (const next of context.breakerState.queue) {
    if (width > limit || !sliceGoesOn(next)) break;
    width += context.segAdvance(next as LayoutTextSeg);
  }
  return width;
}

/** FORMATTING_SEAM_NO_BREAK: whether the queued `next` goes on with the
 * in-run piece of the segment before it, with no break at the seam. */
function sliceGoesOn(next: LayoutSeg | undefined): boolean {
  return next !== undefined && 'text' in next && next.continuesPiece === true && next.joinPrev === true;
}

function placedAdvanceExceeds(
  context: BreakOpportunityIteratorContext,
  segment: LayoutTextSeg,
  placedText: string,
  admittedCompressionPx = 0,
): boolean {
  const { breakerState, strAdvance, availW, fitsMeasuredWidth } = context;
  // A line-end U+3000 run hangs as whitespace (word-ideographic-space hang).
  const visible = (lineEndSpaceCharged(context) ? placedText : placedText.replace(/ +$/u, ''))
    .replace(/\u3000+$/u, '');
  // A head admitted by WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND is placed
  // at its compressed advance.
  return !fitsMeasuredWidth(
    visibleLineWidth(context, visible) + strAdvance(segment, visible) - admittedCompressionPx, availW());
}

/** The current line's advance as the head unit's visible-prefix fit sees it:
 * when the placed text adds no visible character, the whole U+0020 suffix the
 * line already ends with (across members) is part of the same line-end run
 * and is excluded as well, unless the policy charges line-end spaces. */
function visibleLineWidth(context: BreakOpportunityIteratorContext, placedVisible: string): number {
  const { breakerState } = context;
  if (placedVisible !== '' || lineEndSpaceCharged(context)) return breakerState.currentWidth;
  return breakerState.currentWidth - lineTrailingSpaceSuffixWidth(breakerState.currentLine, context);
}

/** The advance of the last character of a placed text item: what the item
 * has past the prefix before that character (a prefix is what the placed
 * advances are read by, condensed character-grid units included). */
function lastCharacterAdvance(context: BreakOpportunityIteratorContext, item: LayoutTextSeg, last: string): number {
  const prefix = item.text.slice(0, item.text.length - last.length);
  return item.measuredWidth - (prefix ? context.strNaturalAdvance(item, prefix) : 0);
}

function lineAdvanceFrom(line: readonly LayoutSeg[], start: number): number {
  let width = 0;
  for (let index = start; index < line.length; index += 1) {
    width += (line[index] as { measuredWidth?: number }).measuredWidth ?? 0;
  }
  return width;
}

/** Consume one prepared queue in source order, applying all legal break paths.
 * A narrowed float-gap fragment is a transaction: a forced placement inside it
 * rolls the fragment back (`rejectGap`) and processing resumes from the
 * restored queue in the next admissible window. */
export function iterateBreakOpportunities(
  context: BreakOpportunityIteratorContext,
  hooks?: GapTransactionHooks,
): void {
  const { breakerState, flush } = context;
  const resolveCompletedTabCells = createBidiTabCellResolver();
  while (breakerState.queue.length > 0) {
    const transaction = breakerState.gapTransaction;
    if (transaction?.narrowed) {
      const head = breakerState.queue.peek()!;
      if (transaction.stopBefore && breakerState.currentLine.length > 0
        && sameBoundary(head.src, transaction.stopBefore)) {
        // Replay of a rejected fragment ends before its forced unit.
        flush(undefined, false, head.src);
        continue;
      }
      if (breakerState.currentLine.length === 0) hooks?.captureGapSnapshot();
    }
    const seg = breakerState.queue.shift()!;
    breakerState.inHand = seg;
    try {
      processQueuedSegment(context, seg, resolveCompletedTabCells);
    } catch (error) {
      if (!(error instanceof LineGapRejection) || !hooks) throw error;
      hooks.rejectGap(error);
    }
    breakerState.inHand = undefined;
  }
}

function processQueuedSegment(
  context: BreakOpportunityIteratorContext,
  seg: LayoutSeg,
  resolveCompletedTabCells: ReturnType<typeof createBidiTabCellResolver>,
): void {
  const { breakerState, flush } = context;
  // ── Line-break sentinel ──────────────────────────────
  if ('lineBreak' in seg) {
    // The line being flushed ends at a MANUAL break (§17.3.3.1) — mark it so a
    // justified paragraph left-aligns it like its final line (§17.18.44).
    // Its `w:clear` decides where the next line restarts (performFlush).
    breakerState.breakClear = seg.clear;
    flush(seg.fontSize, true);
    breakerState.breakClear = undefined;
    breakerState.trailingBreakFontSize = seg.fontSize;
    return;
  }
  breakerState.trailingBreakFontSize = null;

  // ── Tab segment ──────────────────────────────────────
  if ('isTab' in seg) {
    processTabSegment(context, seg, resolveCompletedTabCells);
    return;
  }

  // ── Image segment ────────────────────────────────────
  if ('imagePath' in seg) {
    processImageSegment(context, seg);
    return;
  }

  // ── Math segment ─────────────────────────────────────
  if ('math' in seg) {
    processMathSegment(context, seg);
    return;
  }

  // ── Text segment ─────────────────────────────────────
  if ('text' in seg) {
    seg = windowOverlongText(context, seg);
    // A fixed cell returns before ordinary text admission. An authored
    // marker after that complete cell still owns its external word seam;
    // the selector excludes every opportunity inside the cell itself.
    if (seg.fitTextRegionIndex !== undefined && placeOptionalHyphenPrefix(context, seg)) return;
    if (seg.optionalHyphen) {
      context.addToLine(seg, 0, 0, 0, 0);
      return;
    }
  }
  processTextSegment(context, seg as LayoutTextSeg);
}

/** §17.3.1.21 permits one eligible punctuation character past the text
 * extent: whether the mark ending `s` hangs when `s` is placed after
 * `lineWidthPx` of a line (`lineHasContent`) whose last character is
 * `lineEnd()`. The isolated compatibility predicate owns both the
 * CJK-language sets and the bounded parent-run extensions owned by
 * `wordIsOverflowPunctuation`. CJK segments that need an internal split
 * retain their separate overflowPunct-vs-kinsoku rule. One authority for a
 * segment judged alone and for the formatting slice that ends a joined unit
 * (joinedUnitEndHangs). */
function trailingOverflowPunctuationHangs(
  context: BreakOpportunityIteratorContext,
  s: LayoutTextSeg,
  lineWidthPx: number,
  lineHasContent: boolean,
  lineEnd: () => string | undefined,
  following: () => string | undefined = () => queuedFollowingCharacter(context, s),
): boolean {
  const { breakerState, overflowPunct, availW, strAdvance } = context;
  if (!overflowPunct || breakerState.gapTransaction?.endsAtExclusion === true) return false;
  const trimmed = s.text.replace(/ +$/, '');
  // Find the last scalar from the end without walking the visible prefix.
  // An unpaired surrogate occupies one code unit, as in string iteration.
  let overflowOffset = trimmed.length - 1;
  const lastUnit = trimmed.charCodeAt(overflowOffset);
  if (lastUnit >= 0xdc00 && lastUnit <= 0xdfff) {
    const previousUnit = trimmed.charCodeAt(overflowOffset - 1);
    if (previousUnit >= 0xd800 && previousUnit <= 0xdbff) overflowOffset -= 1;
  }
  if (overflowOffset < 0 || !(lineHasContent || overflowOffset > 0)) return false;
  const trailingOverflowCharacter = trimmed.slice(overflowOffset);
  // The mark's own language range where the segment crosses language ranges;
  // text without ranges reads the segment's own facts, as before languages.
  const trailingOverflowRange = s.languageRanges === undefined
    ? undefined : segmentPunctuationRange(s, overflowOffset);
  // §17.3.1.21 permits paragraph-edge hanging, not intrusion into a
  // DrawingML exclusion (§20.4.2.17). A narrowed float gap owns its full ink.
  return !wordLatinLineEndMarkStaysInside(overflowPunct, trailingOverflowCharacter,
      s.rtl === true ? undefined
        : overflowOffset > 0 ? lastCharacterOf(trimmed.slice(0, overflowOffset)) : lineEnd()) &&
    // `word-overflow-punctuation-latin-parent-run`: classify by the parent run.
    wordIsOverflowPunctuation(
      trailingOverflowCharacter,
      trailingOverflowRange ? trailingOverflowRange.langEastAsia : s.eastAsiaLanguage,
      s.overflowPunctuationEastAsianRun === true,
      s.script === 'ascii' || s.script === 'highAnsi',
      s.script === 'complexScript',
      trailingOverflowRange ? trailingOverflowRange.langBidi : s.overflowPunctuationBidiLanguage,
    ) &&
    // word-justification-punctuation-hang, the following character taken
    // across queued segments.
    !wordCjkClosingMarkHangRefused(
      context.cjkClosingMarkHang,
      trailingOverflowCharacter,
      () => trimmed.length < s.text.length
        ? String.fromCodePoint(s.text.codePointAt(trimmed.length)!)
        : following(),
      context.kinsoku,
      s.verticalRun === true,
    ) &&
    // The visible prefix keeps the WORD_KERNED_SPACE_PAIRS seam pair that
    // placement charges (in `lineWidthPx`).
    fitsLineWidth(lineWidthPx + strAdvance(s, trimmed.slice(0, overflowOffset)), availW());
}

function processTextSegment(context: BreakOpportunityIteratorContext, seg: LayoutTextSeg): void {
  const {
    breakerState,
    flush,
    addToLine,
    characterGrid,
    availW,
    textSegmentBox,
    prospectiveSnapAdvance,
    segAdvance,
    strAdvance,
    overflowPunct,
    sameLatinSpaceFace,
  } = context;
  const s = seg as LayoutTextSeg;
  decideLineStartCompression(context, s);
  // WORD_EAST_ASIAN_AUTO_SPACE: a segment fitted after text on this line owes
  // its gap; one that starts the line does not.
  if (s.autoSpaceBeforePt !== undefined) {
    s.autoSpaceLeadingPx = lineEndsWithText(breakerState.currentLine) ? undefined : 0;
  }
  const segmentBox = textSegmentBox(s);
  // WORD_KERNED_SPACE_PAIRS: fit with the pair across the preceding piece's
  // last space; placement re-resolves it against the actual predecessor.
  const kernedSpacePair = kernedSpacePairAdvance(context, s, segmentBox.width);
  s.leadingWordBoundaryPx = kernedSpacePair === 0 ? undefined : kernedSpacePair;
  const w = segmentBox.width + kernedSpacePair;
  const prospectiveWidth = prospectiveSnapAdvance(s, w);
  const h = segmentBox.height;
  const asc = segmentBox.ascent;
  const desc = segmentBox.descent;
  // UAX #29: text that opens a segment inside the cluster of the line's
  // last character (marks, a variation selector, the rest of an emoji
  // sequence, in a run of other formatting) is placed with that character
  // before anything after it is judged, and never starts a line.
  // The seam check considers continuation only when the next segment
  // starts at or above U+0300.
  if (s.text.charCodeAt(0) >= 0x300
    && placedUnitOf(s) === undefined && s.fitTextRegionIndex === undefined && !s.tateChuYoko) {
    const continuation = lineClusterContinuation(breakerState.currentLine, s);
    const whole = continuation >= s.text.length;
    // A segment that goes on past the cluster and fits is placed whole as
    // it is by the paths below.
    if (continuation > 0 && (whole || !fitsLineWidth(breakerState.currentWidth + prospectiveWidth, availW()))) {
      if (whole && requeueWiderWindow(context, s)) return;
      const head = s.text.slice(0, continuation);
      const headWidth = whole ? w : context.strNaturalAdvance(s, head);
      const headSegment: LayoutTextSeg = whole ? s : {
        ...s,
        ...RESET_SLICED_TEXT_MEASUREMENT,
        text: head,
        measuredWidth: headWidth,
        ...slicedTextMetadata(s, 0, continuation),
      };
      // The rest of the cluster does not fit beside its first character: the
      // line ends at the legal break before the cluster, which moves down
      // whole. Only when nothing before it can stay does it overflow here.
      // It is judged by the advance placement commits, character-grid cells
      // included (prospectiveSnapAdvance).
      if (!fitsLineWidth(breakerState.currentWidth + prospectiveSnapAdvance(headSegment, headWidth), availW())) {
        const retraction = context.retractLineEndForbidden(s, () => true);
        if (retraction.kind === 'retracted') {
          flush(undefined, false, retraction.tail.src);
          breakerState.queue.unshift(s);
          queueRetraction(breakerState.queue, retraction);
          return;
        }
      }
      if (whole) {
        s.measuredWidth = w;
        addToLine(s, w, h, asc, desc);
        return;
      }
      addToLine(headSegment, headWidth, h, asc, desc);
      context.queueEmergencyTail(s, continuation);
      // FORMATTING_SEAM_NO_BREAK: the rest of a formatting slice of SEA
      // text goes on with its dictionary word as the slice would without
      // the marks that lead it, unless a dictionary break follows them.
      if (s.continuesPiece === true && s.seaPiece !== undefined && !s.seaBreaks?.includes(continuation)) {
        (breakerState.queue.peek() as LayoutTextSeg).joinPrev = true;
      }
      return;
    }
  }
  const paragraphFinalIdeographicSpaceTail = s.paragraphFinalIdeographicSpaceTail === true;
  const paragraphFinalIdeographicSpaceCount = s.paragraphFinalIdeographicSpaceCount ?? 0;
  const paragraphFinalIdeographicSpaceLocalCount = s.paragraphFinalIdeographicSpaceLocalCount ?? 0;
  const visibleBeforeParagraphFinalTail = paragraphFinalIdeographicSpaceTail
    ? s.text.slice(0, Math.max(0, s.text.length - paragraphFinalIdeographicSpaceLocalCount))
    : s.text;
  // A ruby cell's unit (WORD_RUBY_ALIGN_PLACEMENT, placedUnitOf) is never
  // cut: every path below that splits, hangs or admits a segment by itself
  // defers to placeRubyCell.
  const rubyCell = placedUnitOf(s) !== undefined;
  if (
    !rubyCell &&
    paragraphFinalIdeographicSpaceTail &&
    paragraphFinalIdeographicSpaceCount > 1 &&
    visibleBeforeParagraphFinalTail.length > 0
  ) {
    const visibleSegment: LayoutTextSeg = {
      ...s,
      ...RESET_SLICED_TEXT_MEASUREMENT,
      text: visibleBeforeParagraphFinalTail,
      paragraphFinalIdeographicSpaceTail: undefined,
      paragraphFinalIdeographicSpaceLocalCount: undefined,
      paragraphFinalIdeographicSpaceCount: undefined,
      paragraphFinalIdeographicSpaceTailStart: undefined,
      measuredWidth: 0,
      ...slicedTextMetadata(s, 0, visibleBeforeParagraphFinalTail.length),
    };
    const trailingSegment: LayoutTextSeg = {
      ...s,
      ...RESET_SLICED_TEXT_MEASUREMENT,
      text: s.text.slice(visibleBeforeParagraphFinalTail.length),
      paragraphFinalIdeographicSpaceLocalCount,
      joinPrev: undefined,
      hardJoinPrev: undefined,
      paragraphFinalIdeographicSpaceTailStart: true,
      measuredWidth: 0,
      ...slicedTextMetadata(s, visibleBeforeParagraphFinalTail.length, s.text.length),
      src: s.src
        ? advanceLineBoundary(s.src!, visibleBeforeParagraphFinalTail.length)
        : undefined,
    };
    breakerState.queue.unshift(trailingSegment);
    breakerState.queue.unshift(visibleSegment);
    return;
  }
  if (
    !rubyCell &&
    paragraphFinalIdeographicSpaceTail &&
    /^\u3000+$/u.test(s.text) &&
    s.paragraphFinalIdeographicSpaceTailStart === true
  ) {
    const currentLineHasVisibleText = breakerState.currentLine.some(
      (candidate) => 'text' in candidate && /[^\u3000]/u.test(candidate.text),
    );
    if (currentLineHasVisibleText) {
      let trailingTailWidth = w;
      const tail: LineStartPiece[] = [{ segment: s, text: s.text }];
      for (const candidate of breakerState.queue) {
        if (!('text' in candidate) || candidate.paragraphFinalIdeographicSpaceTail !== true) break;
        trailingTailWidth += segAdvance(candidate);
        tail.push({ segment: candidate, text: candidate.text });
      }
      if (!fitsLineWidth(breakerState.currentWidth + trailingTailWidth, availW())) {
        if (!endLineBefore(context, s, trailingTailWidth, undefined, () => ({ pieces: tail, width: trailingTailWidth }))) {
          breakerState.queue.unshift(s);
        }
        return;
      }
    }
  }

  // ECMA-376 §17.3.2.14: a fit region is an atomic fixed-width cell. The
  // first segment judges the WHOLE resolved region; after an optional flush,
  // every member is added without entering the CJK/overlong-word split paths.
  // This also handles a target wider than the line: it overflows as one unit
  // instead of violating the required internal non-wrap boundary.
  if (s.fitTextRegionIndex !== undefined && !rubyCell) {
    if (s.fitTextRegionStart) {
      const regionWidth = measureFitTextUnit(s, breakerState.queue, context);
      if (
        breakerState.currentLine.length > 0 &&
        !fitsLineWidth(breakerState.currentWidth + regionWidth, availW()) &&
        !recordOnDemandFixedUnit(context, regionWidth)
      ) {
        // The region is one fixed cell, off the grid's blocks.
        if (endLineBefore(context, s, regionWidth, undefined,
          () => ({ pieces: [{ segment: s, naturalPx: regionWidth }], width: regionWidth }))) return;
      }
      // The region is one fixed cell: it cannot be forced into a narrower gap.
      if (breakerState.currentLine.length === 0 && !context.fitsMeasuredWidth(regionWidth, availW())) {
        context.forcedPlacement(regionWidth);
      }
    }
    s.measuredWidth = w;
    addToLine(s, w, h, asc, desc);
    return;
  }
  // A terminal separator may collapse when this word becomes line-final;
  // visible glyphs still need to fit at their natural measured advance.
  const trimmed = s.text.replace(/ +$/, '');
  // Subtract the full-model advance of the trimmed text (not the natural width)
  // so the grid delta, w:w scale and w:spacing pitch on the retained glyphs all
  // cancel and trailingSpaceW is the bare trailing-space advance — keeping `w`
  // and `wForFit` on the one advance model (`strAdvance` == the model behind `w`).
  // A seam pair before visible glyphs belongs to them; a separator-only piece
  // owns its pair with the preceding glyph, as a piece measured with its own
  // trailing space does (WORD_KERNED_SPACE_PAIRS).
  const trailingSpaceW = snapToCharsClass(s, characterGrid)
    ? 0
    : s.text.endsWith(' ')
      ? w - (trimmed ? kernedSpacePair : 0) - strAdvance(s, trimmed)
      : 0;
  s.latinNaturalTrailingSpacePx =
    trailingSpaceW > 0 &&
    // One U+0020 after a word. A separator emitted as its own run is outside
    // both observed classes and makes the line inhomogeneous.
    s.latinSpaceCompressionEligible === true &&
    /^[^ ]+ $/u.test(s.text)
      ? trailingSpaceW
      : undefined;
  s.latinSpaceCompressionPx = undefined;
  // WORD_COMPRESSED_SPACE_LINE_FIT: the trailing U+0020 of a word, or a
  // space-only run after visible content, are shrinkable spaces of a mixed line.
  const mixedSpaces =
    s.mixedSpaceAverageWidthRatio !== undefined &&
    trailingSpaceW > 0 &&
    !trimmed.includes(' ') &&
    (trimmed.length > 0 ||
      // O(1) from the reversible line summary (no per-segment line scan).
      mixedLineHasVisibleText(breakerState));
  s.mixedNaturalTrailingSpacePx = mixedSpaces ? trailingSpaceW : undefined;
  s.mixedNaturalTrailingSpaceCount = mixedSpaces ? s.text.length - trimmed.length : undefined;
  // WORD_RTL_LINE_END_SPACE_HANGS: a right-to-left line, like a left-to-right
  // one, fits by its visible prefix (wordWrap off keeps the space charged).
  const fitWidthFor = (
    widthPx: number,
    trailingSpacePx: number,
    next: LayoutSeg | undefined,
    pieces?: readonly { readonly segment: LayoutSeg }[],
  ): number => {
    const fit = wordVisiblePrefixFitWidthPx(widthPx, trailingSpacePx, lineEndSpaceCharged(context));
    const finalSpacePx = mode15FinalSpaceChargePx(context, pieces ? pieces.at(-1)!.segment : s, next);
    if (finalSpacePx !== undefined) return widthPx + finalSpacePx;
    // Only a candidate its hanging space alone admits needs that space's
    // drawn side; a space drawn inside the line stays charged.
    if (fit === widthPx || !context.baseRtl
      || context.fitsMeasuredWidth(breakerState.currentWidth + widthPx, availW())
      || !context.fitsMeasuredWidth(breakerState.currentWidth + fit, availW())) return fit;
    return rtlLineEndSpaceInside(context, pieces ? pieces.map((piece) => piece.segment) : [s]) ? widthPx : fit;
  };
  const wForFit = fitWidthFor(prospectiveWidth, trailingSpaceW, breakerState.queue.peek());
  // ECMA-376 §17.3.1.33 does not prescribe a line-breaking tolerance.
  // Word-for-Mac controls with Calibri and Arial, left/center/right aligned
  // 10pt table cells, wrap a trailing Latin word below its natural advance
  // boundary (including <1pt overflow). Times New Roman differs by a
  // sub-point at that boundary, so this is a conservative library fit policy,
  // not a claim that every Office face and script has identical break points.
  // An earlier global 25%-of-spaces allowance pulled words up even when Word
  // did not; it also had no proven bound matching paint compression.
  // Dictionary-SEA candidate (Thai/Lao/Khmer; grapheme-fill Myanmar/Tibetan
  // stays on its per-cluster greedy path). Per-codepoint scan: a rare segment
  // mixing both SEA families is not dictionary-SEA, so
  // it keeps the pre-#991 greedy path instead of moving a grapheme-fill span
  // inside an atomic chunk.
  const sDictSea = s.seaBreaks !== undefined && isDictionarySeaText(s.text);
  // Gates WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND admission scans to the
  // paragraphs that carry compressible marks.
  if (s.punctuationCompressionCapacities !== undefined) breakerState.punctuationMarksSeen = true;

  // Atomic glued group: when THIS segment starts a glued group (its followers
  // in the queue are `joinPrev` pieces — small-caps case-pieces of the SAME
  // word like "I" then "NTRODUCTION", or a UAX#14 LB13 non-starter authored in
  // its own run like a trailing "," / "。"), the per-segment wrap below would
  // let the group split across lines. Pre-measure it and, if it does not fit on
  // the current (non-empty) line, flush so it starts fresh.
  //
  // ONLY when the lead segment is NOT itself CJK-breakable. A glued group whose
  // lead is a CJK run (e.g. "…通過する" + "。") is NOT atomic: the run splits at
  // an inter-CJK boundary and the trailing non-starter stays on its LAST piece
  // (§17.3.1.16 kinsoku keeps it off the next line's head when enabled — the
  // default; with kinsoku off it may lead the line, as it did before PR #602).
  // Pre-flushing the whole run instead leaves the prior line far short, which a
  // `both` line then stretches wide in a justified paragraph. `joinPrev`
  // stays a pure "this is a non-starter" marker; the atomic-vs-breakable decision lives here. A
  // non-breakable Latin / small-caps lead is genuinely atomic, so the pre-flush
  // (and the over-long-word char-break path below) still applies there.
  // Complete-unit justified admission precedes the ordinary natural-only
  // joined-unit preflight, so a style/source seam cannot bypass compression.
  s.measuredWidth = w;
  // A whole word after an ideograph owns a WORD_EAST_ASIAN_AUTO_SPACE gap of
  // the justified-compression family; it is admitted as one unit either way.
  // Admission-only paragraphs keep the ordinary natural-fit authority. A
  // complete single piece that already fits needs neither a second box/space
  // acquisition nor a contraction model. Pending/refused units and accepted
  // contraction retain their existing owner; source followers and internal
  // opportunities defer to the complete-unit path below.
  const completeUnitFitApplies = !prefersWholeWordAtScriptBoundary(context, s) || s.autoSpaceBeforePt !== undefined;
  const ordinaryAdmissionCertified = completeUnitFitApplies
    && context.justifiedCompressionAdmissionOnly === true
    && justifiedCompressionApplies(context)
    && breakerState.justifiedUnitEnd === undefined
    && !(breakerState.justifiedCompressionPx > 0)
    && !s.optionalHyphenWord && s.explicitBreaks === undefined
    && context.fitsMeasuredWidth(breakerState.currentWidth + wForFit, availW())
    && candidateUnitIsSingleton(s, breakerState.queue.peek());
  if (!rubyCell && completeUnitFitApplies && !ordinaryAdmissionCertified
    && fitJustifiedCompression(context, s,
      context.justifiedCompressionAdmissionOnly === true ? segmentBox : undefined,
      // §17.3.1.16 under the tables: a line ended before a refused unit
      // moves its line-end-forbidden end down with it, as endLineBefore does
      // for every other unit.
      perLanguageTables(context.kinsoku) ? (width, pieces, piecesWidth) => {
        if (!endLineBefore(context, s, width, undefined, () => ({ pieces, width: piecesWidth }))) breakerState.queue.unshift(s);
      } : undefined)) return;
  // A declined justified candidate re-measured its box; restore the fitted pair.
  s.leadingWordBoundaryPx = kernedSpacePair === 0 ? undefined : kernedSpacePair;
  s.measuredWidth = w;
  // The authored opportunity follows the existing whole-unit justified fit;
  // it must not introduce a wrap before a word admitted by that policy.
  if (!rubyCell && placeOptionalHyphenPrefix(context, s)) return;
  const fittedPredecessor = breakerState.currentLine.at(-1);
  if (prepareAtomicTextFit(context, { s, w, trailingSpaceW, sDictSea, fitWidthFor })) return;
  // A pre-flush (an atomic group or a SEA chunk moved to a fresh line) leaves
  // every admission value above fitted against the previous line's
  // predecessor. With a WORD_KERNED_SPACE_PAIRS pair in them, judge the piece
  // again at the new line start, where it takes no pair. Without one, the
  // values are unchanged and the established path continues.
  if (kernedSpacePair !== 0 && breakerState.currentLine.at(-1) !== fittedPredecessor) {
    s.leadingWordBoundaryPx = undefined;
    breakerState.queue.unshift(s);
    return;
  }

  // FORMATTING_SEAM_NO_BREAK: a mark hangs at the end of its segment; the
  // one a formatting seam only cuts it from goes on in the next slice.
  const admitsTrailingOverflowPunctuation = !sliceGoesOn(breakerState.queue.peek()) && trailingOverflowPunctuationHangs(
    context, s, breakerState.currentWidth + kernedSpacePair, breakerState.currentLine.length > 0,
    () => lineEndCharacter(breakerState.currentLine));

  // WORD_COMPRESSED_SPACE_LINE_FIT: once a mixed line's spaces are shrunk, a
  // following unit (such as a closing mark split into its own source run) is
  // judged by the same reduction rule; joined and split runs must agree.
  if (!rubyCell && breakerState.mixedSpace.compressed && mixedCandidateMayShrink(breakerState, s.text, s)) {
    const required = context.mixedSpaceRequirement(mixedSeamCandidate(context, s, s.text, wForFit));
    if (required !== undefined) {
      s.measuredWidth = w;
      addToLine(s, w, h, asc, desc);
      context.appendQueuedIdeographicSpaceSegment(s);
      return;
    }
  }

  // A line already admitted using this homogeneous-face rule cannot lend
  // that prior compression to a later mixed-face candidate. Its allocation
  // is finalized here, and the new route starts a fresh line.
  if (
    breakerState.latinAppliedPerGap > 0 &&
    (!breakerState.latinLineHomogeneous ||
      !breakerState.latinLineFace ||
      !sameLatinSpaceFace(s, breakerState.latinLineFace))
  ) {
    if (!endLineBefore(context, s, wForFit, undefined,
      () => ({ pieces: [{ segment: s, text: s.text }], width: prospectiveWidth }))) breakerState.queue.unshift(s);
    return;
  }

  placeOrSplitText(context, {
    s,
    w,
    h,
    asc,
    desc,
    wForFit,
    prospectiveWidth,
    paragraphFinalIdeographicSpaceTail,
    admitsTrailingOverflowPunctuation,
  });
}

function processMathSegment(context: BreakOpportunityIteratorContext, seg: LayoutMathSeg): void {
  const {
    breakerState,
    flush,
    addToLine,
    scale,
    availW,
    setMeasureFont,
    fontFamilyClasses,
    measurement,
  } = context;

  const render = seg.mathMetadata;
  if (!render || render.available === false) {
    const emPx = seg.fontSize * scale;
    setMeasureFont(buildFont(false, false, emPx, null, fontFamilyClasses));
    const m = measurement.measureCurrentText(seg.fallbackText);
    const w = m.width;
    const asc = m.fontBoundingBoxAscent ?? m.actualBoundingBoxAscent ?? emPx * SYNTHETIC_ASCENT_EM;
    const desc = m.fontBoundingBoxDescent ?? m.actualBoundingBoxDescent ?? emPx * SYNTHETIC_DESCENT_EM;
    seg.measuredWidth = w;
    seg.mathAscent = asc;
    seg.mathDescent = desc;
    if (breakerState.currentLine.length > 0 && !fitsLineWidth(breakerState.currentWidth + w, availW())
      && !recordOnDemandFixedUnit(context, w)) {
      flush(undefined, false, seg.src);
    }
    if (breakerState.currentLine.length === 0 && !fitsLineWidth(w, availW())) context.forcedPlacement(w);
    addToLine(seg, w, seg.fontSize, Math.max(asc, emPx * SYNTHETIC_ASCENT_EM), Math.max(desc, emPx * SYNTHETIC_DESCENT_EM));
    return;
  }
  const emPx = seg.fontSize * scale;
  const w = render.widthEm * emPx;
  const asc = render.ascentEm * emPx;
  const desc = render.descentEm * emPx;
  seg.measuredWidth = w;
  // Ink extents (from the MathJax SVG viewBox) position the rasterized
  // glyph relative to the baseline when drawing.
  seg.mathAscent = asc;
  seg.mathDescent = desc;
  // …but the LINE BOX must reserve at least a normal single line for the
  // run's font size. A short equation — e.g. a lone "−" — has near-zero ink
  // height; using that as the line height would collapse the line (and the
  // table row) and pin the glyph to the very top of the cell. Floor to the
  // font's natural ascent/descent so math occupies a full line like text
  // does (tall math — fractions, big operators — keeps its larger ink box).
  const lineAsc = Math.max(asc, emPx * SYNTHETIC_ASCENT_EM);
  const lineDesc = Math.max(desc, emPx * SYNTHETIC_DESCENT_EM);
  if (breakerState.currentLine.length > 0 && !fitsLineWidth(breakerState.currentWidth + w, availW())
    && !recordOnDemandFixedUnit(context, w)) {
    flush(undefined, false, seg.src);
  }
  if (breakerState.currentLine.length === 0 && !fitsLineWidth(w, availW())) context.forcedPlacement(w);
  addToLine(seg, w, seg.fontSize, lineAsc, lineDesc);
  return;
}

function processImageSegment(context: BreakOpportunityIteratorContext, seg: LayoutImageSeg): void {
  const { breakerState, flush, addToLine, scale, availW } = context;

  if (seg.anchor) {
    seg.measuredWidth = 0;
    return;
  }
  if (seg.markerMetric) {
    seg.measuredWidth = 0;
    context.admitLineMetric(seg, seg.heightPt, seg.heightPt * scale);
    return;
  }
  if (seg.listLabel !== undefined) {
    // A picture label follows its font's zero-advance metric at the start of
    // the paragraph, so the line's ascent so far is that font's ascent: the
    // box's top while the line is sized. It extends the descent at most.
    const inset = 2 * LIST_LABEL_PICTURE_INSET_PT;
    const w = (seg.widthPt + inset) * scale;
    const boxPx = (seg.heightPt + inset) * scale;
    seg.measuredWidth = w;
    addToLine(seg, w, seg.heightPt + inset, 0, Math.max(0, boxPx - breakerState.lineAscent));
    return;
  }
  const w = seg.widthPt * scale;
  const h = seg.heightPt;
  const { ascentPx: asc, descentPx: desc } = wordInlineObjectPositionedExtentPx(
    seg.heightPt * scale, (seg.positionPt ?? 0) * scale,
  );
  seg.measuredWidth = w;
  if (breakerState.currentLine.length > 0 && !fitsLineWidth(breakerState.currentWidth + w, availW())
    && !recordOnDemandFixedUnit(context, w)) {
    flush(undefined, false, seg.src);
  }
  if (breakerState.currentLine.length === 0 && !fitsLineWidth(w, availW())) context.forcedPlacement(w);
  addToLine(seg, w, h, asc, desc);
  return;
}

/** Commit a cell already proven to fit its band. Keeping the aligned cell's
 * measurement path preserves ordinary TOC/field allocation, while callers leave
 * oversized cells in the queue for normal legal-break and emergency fitting. */
function commitAlignedTabCell(context: BreakOpportunityIteratorContext): void {
  const {
    breakerState, scale, addToLine, measureText, verticalInkExtra, characterGrid, measurement,
  } = context;
  while (breakerState.queue.length > 0) {
    const q = breakerState.queue.peek()!;
    if ('isTab' in q || 'lineBreak' in q) break;
    breakerState.queue.shift();
    if ('imagePath' in q) {
      const w = q.widthPt * scale;
      q.measuredWidth = w;
      const { ascentPx, descentPx } = wordInlineObjectPositionedExtentPx(
        q.heightPt * scale, (q.positionPt ?? 0) * scale,
      );
      addToLine(q, w, q.heightPt, ascentPx, descentPx);
    } else if ('math' in q) {
      addToLine(q, q.measuredWidth || 0, q.fontSize, q.mathAscent || 0, q.mathDescent || 0);
    } else {
      const m = measureText(q);
      // #1014 — fold the vo=Tr ink deficit into the committed advance too.
      // The same-line WORD_EAST_ASIAN_AUTO_SPACE gap is part of the cell.
      const w = segAdvanceWidth(
        q,
        m.width + verticalInkExtra(q, q.text),
        characterGrid,
        scale,
        measurement.condensedAdvanceUnits(q, q.text, 0, characterGrid, context.reservePrefixWork),
      ) + leadingAutoSpacePx(context, q);
      q.measuredWidth = w;
      const asc =
        m.fontBoundingBoxAscent ?? m.actualBoundingBoxAscent ?? q.fontSize * scale * SYNTHETIC_ASCENT_EM;
      const desc =
        m.fontBoundingBoxDescent ?? m.actualBoundingBoxDescent ?? q.fontSize * scale * SYNTHETIC_DESCENT_EM;
      addToLine(q, w, q.fontSize, asc, desc);
    }
  }
}

/**
 * Allocation available to an aligned (right/center/decimal) ordinary tab cell.
 *
 * ECMA-376 §17.3.1.37 positions custom stops relative to the page margins and
 * does not bound them by the paragraph's trailing indent. So on a line that
 * no float narrows, an aligned ordinary cell may extend to the text margin
 * (or the indent edge when a negative indent lies beyond it) wherever no
 * exclusion intersects that extension on the line; the pass records it as
 * `lineMarginExtension`. A line that uses it carries the extension as part of
 * its band, so alignment and justification slack are measured against the
 * same allocation. Positional tabs, ordinary text and left tabs keep the
 * actual band; a float-narrowed window keeps it too, since the #1672 Word
 * controls overlap floats and that overlap is not emulated.
 */
function alignedTabCellAvailW(context: BreakOpportunityIteratorContext): number {
  return lineBandW(context) + context.breakerState.lineMarginExtension;
}

/** Whether a tab's cell aligns to its stop (right, centre, decimal or an
 * aligned positional tab) rather than starting there: such a cell takes no
 * WORD_KASHIDA_LINE_FIT reserve, in either direction. */
function tabCellIsAligned(
  seg: LayoutTabSeg,
  stop: () => { alignment: Parameters<typeof tabAlignmentRole>[0] } | null | undefined,
): boolean {
  if (seg.ptab) return seg.ptab.alignment !== 'left';
  const resolved = stop();
  return resolved !== null && resolved !== undefined && tabAlignmentRole(resolved.alignment) !== 'leading';
}


/** The line's band width, without the WORD_KASHIDA_LINE_FIT reserve: an
 * aligned tab cell may reach its stop anywhere in the band. */
function lineBandW(context: BreakOpportunityIteratorContext): number {
  const { breakerState, firstIndent, widthPolicy } = context;
  return widthPolicy !== 'bounded'
    ? Number.POSITIVE_INFINITY
    : breakerState.lineMaxWidth - (breakerState.isFirst ? firstIndent : 0);
}

/** WORD_TAB_GLUED_TO_FOLLOWING_TEXT: a tab cannot end a line before the text
 * that directly follows it. True when that text, a word in the rule's measured
 * scope (wordTabGlueUnit), does not fit behind a gap of `gap`, so the line
 * must break before the tab. Out of scope, and where no automatic break can
 * occur (intrinsic or unwrapped acquisition), it never forces the break. */
function tabFollowingUnitOverflows(context: BreakOpportunityIteratorContext, gap: number): boolean {
  const { breakerState } = context;
  if (breakerState.currentLine.length === 0 || context.widthPolicy !== 'bounded'
    || glueLineNarrowed(context)) return false;
  const [head, follower] = breakerState.queue.peekPair();
  if (!wordTabGlueUnit(head, follower, context.characterGrid?.type === 'snapToChars', context.baseRtl)) return false;
  return !context.fitsMeasuredWidth(
    breakerState.currentWidth + gap + context.minimalLegalTextWidth(head),
    context.availW(),
  );
}

/** WORD_TAB_GLUED_TO_FOLLOWING_TEXT was measured on lines no float narrows;
 * a float-narrowed line (or a gap beside a float) keeps the earlier behaviour,
 * where WORD_TAB_DISPLACED_READING_FRAME and WORD_FLOAT_GAP_FLOW own it. */
function glueLineNarrowed(context: BreakOpportunityIteratorContext): boolean {
  const { breakerState, maxWidth } = context;
  return breakerState.lineXOffset !== 0 || breakerState.lineMaxWidth !== maxWidth
    || breakerState.gapTransaction?.narrowed === true;
}

/** Whether the cell after a decimal tab holds a real decimal separator (the
 * first '.', as decimalAlignmentPoint finds it) rather than only the numeric
 * fallback alignment point. */
function alignedCellHasDecimalSeparator(context: BreakOpportunityIteratorContext): boolean {
  for (const item of context.breakerState.queue) {
    if ('isTab' in item || 'lineBreak' in item) return false;
    if ('text' in item && item.text.includes('.')) return true;
  }
  return false;
}

/** Whether the cell after an aligned tab ends at a later tab rather than at a
 * line break or the paragraph end. WORD_ALIGNED_TAB_CELL_FIT_BACK was
 * measured on lines whose fitted cell is the line's last (single end, center
 * and decimal stops; blk-0898-tabs-rtl E/C/D rows): the elastic gap takes the
 * room the line leaves, which a later stop on the same line would take too.
 * That interaction was not measured, so such a cell keeps the earlier
 * stop-aligned allocation (LTR) or the bidi walk's in-place fit (RTL). */
function alignedCellEndsAtTab(context: BreakOpportunityIteratorContext): boolean {
  for (const item of context.breakerState.queue) {
    if ('isTab' in item) return true;
    if ('lineBreak' in item) return false;
  }
  return false;
}

/** Per pass, the advance from each queued item to the paragraph end or the
 * next line break. Each item is measured once, so consecutive displaced tabs
 * do not rescan the rest of the paragraph (linear in the paragraph). */
const paragraphRestWidths = new WeakMap<object, WeakMap<LayoutSeg, number>>();
function paragraphRestWidth(context: BreakOpportunityIteratorContext): number {
  const { breakerState, scale } = context;
  let cache = paragraphRestWidths.get(breakerState);
  if (!cache) paragraphRestWidths.set(breakerState, cache = new WeakMap());
  const visited: [LayoutSeg, number][] = [];
  let restPx = 0;
  for (const item of breakerState.queue) {
    const known = cache.get(item);
    if (known !== undefined) {
      restPx = known;
      break;
    }
    if ('lineBreak' in item) break;
    visited.push([item, 'text' in item ? context.segAdvance(item)
      : 'math' in item ? item.measuredWidth
        : 'imagePath' in item && !item.anchor ? item.widthPt * scale : 0]);
  }
  for (let index = visited.length - 1; index >= 0; index -= 1) {
    restPx += visited[index]![1];
    cache.set(visited[index]![0], restPx);
  }
  return restPx;
}

function processTabSegment(
  context: BreakOpportunityIteratorContext,
  seg: LayoutTabSeg,
  resolveCompletedTabCells: ReturnType<typeof createBidiTabCellResolver>,
): void {
  const {
    breakerState,
    flush,
    baseRtl,
    addToLine,
    scale,
    firstIndent,
    tabOriginPx,
    maxWidth,
    marginRightPx,
    tabFollowWidth,
    tabStops,
    defaultTabPt,
    tabFollowingMetrics,
    availW,
  } = context;
  seg.marginAllocation = false;
  seg.alignedGapLimit = undefined;
  seg.alignedFitBack = undefined;
  seg.alignedCellWidth = undefined;
  seg.alignedCellDecimal = undefined;
  seg.alignedCellPhysicalDecimal = undefined;
  seg.windowOverflow = undefined;
  seg.resolvedAlignment = undefined;
  const displacedFrame = seg.displacedFloatTabFrame === true;
  // WORD_TAB_DISPLACED_READING_FRAME scope: before mode 15 a float-narrowed
  // line keeps a displaced cell past its window only when the rest of the
  // paragraph (every later cell to the paragraph end or line break) could
  // stand on one line; the measured paragraphs were one or two tabs before a
  // single word or a six-word cell. Longer content must break anyway, and its
  // break was not measured, so it keeps the window containment (an empty cell
  // before a long one included). A later gap on the same baseline (a
  // WORD_FLOAT_GAP_FLOW continuation) was not measured either and keeps the
  // containment.
  const overflowsWindowWhole = (): boolean => displacedFrame
    && !breakerState.gapTransaction?.cursor
    && paragraphRestFitsLine();
  const paragraphRestFitsLine = (): boolean => paragraphRestWidth(context) <= maxWidth;
  const breakBeforeTab = (): void => {
    flush(undefined, false, seg.src);
    breakerState.queue.unshift(seg);
  };
  const tabAscent = seg.fontSize * scale
    * (seg.textOwnedLineBox ? seg.lineBoxAscentRatio ?? 0 : SYNTHETIC_ASCENT_EM);
  const tabDescent = seg.fontSize * scale
    * (seg.textOwnedLineBox ? seg.lineBoxDescentRatio ?? 0 : SYNTHETIC_DESCENT_EM);

  // WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND: a line kept by an admitted
  // overflow ends before a tab. The tab is a capacity boundary, so accepting
  // it (a provisional bidi stop, or a positional tab of no width) would take
  // away the capacity the admission spent and leave the line overflowing.
  if (breakerState.punctuationCompressionPx > 0 && breakerState.currentLine.length > 0
    && !context.fitsMeasuredWidth(breakerState.currentWidth, availW())) {
    breakBeforeTab();
    return;
  }

  // Ordinary RTL stops still require the complete cell's visual order. A
  // positional tab additionally owns a normative next-line decision, which
  // must happen here, while the queue can still move (§17.3.3.23).
  if (baseRtl) {
    let oversizedMarginLeading = false;
    if (seg.ptab) {
      const input = { ...context, ...breakerState, ...(context.lineFit ? { fitWidth: availW() } : {}) };
      breakerState.currentWidth += resolveCompletedTabCells(input);
      const { startPen, leftLimit, frame } = bidiTabFrame(input);
      const followingWidth = tabFollowingMetrics().totalWidth;
      const box = wordPositionalTabReferenceBox(
        seg.ptab.relativeTo === 'indent' ? frame.indentStart : 0,
        seg.ptab.relativeTo === 'indent' ? frame.indentEnd : leftLimit,
        frame.bandStart, frame.bandEnd, frame.narrowed);
      // Library scope policy preserves the established no-float normal-fitting
      // contract for an oversized leading margin cell. Its complete contents
      // cannot align within the reference, so retain the ordinary automatic
      // gap used by that contract, without claiming an additional observed rule.
      oversizedMarginLeading = !frame.narrowed && seg.ptab.alignment === 'left'
        && seg.ptab.relativeTo === 'margin' && followingWidth > box.end - box.start;
      const target = positionalTabTarget(seg.ptab.alignment, box.start, box.end, followingWidth);
      if (target < startPen + breakerState.currentWidth && breakerState.currentLine.length > 0
        && !positionalTabReachableOnDemand(context, seg.ptab.alignment, box.start, box.end,
          followingWidth, startPen + breakerState.currentWidth)) {
        breakBeforeTab();
        return;
      }
    }
    const input = { ...context, ...breakerState, ...(context.lineFit ? { fitWidth: availW() } : {}) };
    const { startPen, frame } = bidiTabFrame(input);
    // WORD_ALIGNED_TAB_CELL_FIT_BACK: an ordinary start stop keeps its gap
    // while its cell fills the line (#2050), so it is resolved here, before
    // fitting, in the same reading frame as paint. End, center and decimal
    // gaps stay provisional: the bidi walk lets them take only the room the
    // fitted cell leaves. Earlier cells are complete when another tab is
    // reached; charging their resolved gaps keeps the next cell in the band
    // and visits each cell once (createBidiTabCellResolver). Positional tabs
    // keep their established cases: a float-narrowed line, an oversized
    // margin-relative leading cell and an indent-relative reference. The
    // measured bidi rows held right-to-left (w:rtl) runs after the tab; a cell
    // that starts with another run keeps the earlier provisional gap, which
    // the bidi walk may shrink as text fits (unmeasured direction mix).
    const head = breakerState.queue.peek();
    const rtlCellInScope = !seg.ptab && head !== undefined && 'text' in head && head.rtl === true;
    if (rtlCellInScope || frame.narrowed || oversizedMarginLeading || seg.ptab?.relativeTo === 'indent') {
      breakerState.currentWidth += resolveCompletedTabCells(input);
      const pen = startPen + breakerState.currentWidth;
      const stop = seg.ptab && !oversizedMarginLeading ? undefined : nextLineTabStop(pen,
        context.bidiCustomStopsPx, context.bidiIntervalPx, frame.leadingShift, displacedFrame);
      // The stop placement resolved for an ordinary tab (intrinsic minima read it).
      if (!seg.ptab) seg.resolvedAlignment = stop?.alignment ?? 'left';
      const leading = seg.ptab ? seg.ptab.alignment === 'left'
        : !stop || tabAlignmentRole(stop.alignment) === 'leading';
      if (leading) {
        const target = seg.ptab && !oversizedMarginLeading
          ? wordPositionalTabReferenceBox(
            seg.ptab.relativeTo === 'indent' ? frame.indentStart : 0,
            seg.ptab.relativeTo === 'indent' ? frame.indentEnd : input.marginRightPx + tabOriginPx,
            frame.bandStart, frame.bandEnd, frame.narrowed).start
          : stop?.pos ?? pen;
        // WORD_KASHIDA_LINE_FIT: content after a leading stop ends within the
        // line's fit width (the band end when no reserve applies).
        const outOfBand = target > frame.fitEnd;
        // An unnarrowed ordinary stop past the band keeps the bidi walk's
        // margin containment (word-tab-stop-page-edge-clamp), as before.
        if (!(outOfBand && !frame.narrowed && !seg.ptab)) {
          // WORD_TAB_DISPLACED_READING_FRAME: before mode 15 an out-of-window
          // displaced start cell overflows the float window instead of wrapping.
          const overflow = outOfBand && frame.narrowed && !seg.ptab && overflowsWindowWhole();
          if (outOfBand && !overflow && breakerState.currentLine.length > 0) {
            breakBeforeTab();
            return;
          }
          const gap = outOfBand && !overflow ? 0 : Math.max(0, target - pen);
          if (!overflow && !seg.ptab && tabFollowingUnitOverflows(context, gap)) {
            breakBeforeTab();
            return;
          }
          seg.readingGap = gap;
          seg.measuredWidth = gap;
          seg.leader = stop?.leader;
          seg.windowOverflow = overflow || undefined;
          addToLine(seg, gap, seg.fontSize, tabAscent, tabDescent);
          if (overflow) commitAlignedTabCell(context);
          return;
        }
      }
    } else if (!seg.ptab) {
      // Earlier cells are complete when another ordinary tab is reached. Charge
      // their resolved gaps so the next cell cannot overflow the line, but leave
      // this final gap provisional: the bidi walk may shrink it as text fits.
      breakerState.currentWidth += resolveCompletedTabCells(input);
      seg.resolvedAlignment = nextLineTabStop(startPen + breakerState.currentWidth, context.bidiCustomStopsPx,
        context.bidiIntervalPx, frame.leadingShift, displacedFrame)?.alignment ?? 'left';
    }
    seg.readingGap = undefined;
    seg.measuredWidth = 0;
    if (!seg.ptab && frame.narrowed && overflowsWindowWhole()) {
      // An end/center/decimal cell: the bidi walk aligns the complete cell at
      // its displaced stop even past the window (WORD_TAB_DISPLACED_READING_FRAME).
      seg.windowOverflow = true;
      addToLine(seg, 0, seg.fontSize, tabAscent, tabDescent);
      commitAlignedTabCell(context);
      return;
    }
    // WORD_KASHIDA_LINE_FIT reserves nothing for an aligned cell: an end,
    // centre or decimal stop's cell, or a right or centre positional tab's,
    // is admitted against the band, as left-to-right.
    const admittedAligned = lineFitReduced(context) && tabCellIsAligned(seg, () => nextLineTabStop(
      startPen + breakerState.currentWidth, context.bidiCustomStopsPx, context.bidiIntervalPx, frame.leadingShift,
      displacedFrame))
      && context.fitsMeasuredWidth(breakerState.currentWidth + tabFollowingMetrics().totalWidth, lineBandW(context));
    if (!seg.ptab && !admittedAligned && tabFollowingUnitOverflows(context, 0)) {
      breakBeforeTab();
      return;
    }
    // WORD_ALIGNED_TAB_CELL_FIT_BACK: the walk defers a fitted-back gap only
    // for a right-to-left cell (as measured) that is not followed by a later
    // tab (alignedCellEndsAtTab).
    seg.alignedFitBack = rtlCellInScope && !alignedCellEndsAtTab(context) ? true : undefined;
    if (seg.alignedFitBack) {
      // The complete cell, as left-to-right placement measures it.
      const cell = tabFollowingMetrics(seg.resolvedAlignment === 'decimal' ? seg : undefined);
      seg.alignedCellWidth = cell.totalWidth;
      // Only a real separator aligns a fitted-back cell; the numeric fallback
      // of a cell without one was not measured (the walk keeps its old fit).
      const hasSeparator = alignedCellHasDecimalSeparator(context);
      seg.alignedCellDecimal = hasSeparator ? cell.decimalPrefixWidth : undefined;
      seg.alignedCellPhysicalDecimal = hasSeparator ? cell.physicalDecimalOffset : undefined;
    }
    addToLine(seg, 0, seg.fontSize, tabAscent, tabDescent);
    if (admittedAligned) commitAlignedTabCell(context);
    return;
  }

  // LTR pen coordinates include the available line window's displacement.
  // RTL tabs are resolved in reading order by the post-pass above.
  const lineOrigin = breakerState.lineXOffset;
  const narrowed = breakerState.lineXOffset !== 0 || breakerState.lineMaxWidth !== maxWidth;
  const absFromParaX = lineOrigin + breakerState.currentWidth
    + (breakerState.isFirst ? firstIndent : 0);

  // ── ECMA-376 §17.3.3.23 absolute-position tab (<w:ptab>) ──────────────
  // A ptab ignores the paragraph's custom tab stops and the default-tab
  // interval; it advances to a fixed position on the line derived from its
  // `alignment` (§17.18.71) and `relativeTo` (§17.18.73). The `alignment`
  // ALSO governs how the text after the ptab aligns to that position (left /
  // centered / right). All coordinates below are paraX-relative px.
  //
  if (seg.ptab) {
    seg.resolvedAlignment = seg.ptab.alignment;
    const bandLeft = breakerState.lineXOffset + (breakerState.isFirst ? Math.min(0, firstIndent) : 0);
    const bandRight = breakerState.lineXOffset + breakerState.lineMaxWidth;
    const box = wordPositionalTabReferenceBox(
      seg.ptab.relativeTo === 'indent' ? 0 : -tabOriginPx,
      seg.ptab.relativeTo === 'indent' ? maxWidth : marginRightPx,
      bandLeft, bandRight, narrowed);
    // Width of the content that trails the ptab up to the next tab / line end
    // — needed to right-/center-align it against `target` (the trailing text
    // is what aligns to the stop, §17.18.71).
    const followW = tabFollowingMetrics().totalWidth;
    const target = positionalTabTarget(seg.ptab.alignment, box.start, box.end, followW);
    let tabW = target - absFromParaX;
    // §17.3.3.23: "If the alignment location … cannot be found on the current
    // line, because the starting location is past that point, then the tab …
    // shall advance to that location on the next available line." So when the
    // pen already sits past the target, wrap the ptab (and its trailing
    // content) to a fresh line — unless the line is empty (nowhere to wrap).
    if (tabW < 0) {
      if (breakerState.currentLine.length > 0
        && !positionalTabReachableOnDemand(context, seg.ptab.alignment, box.start, box.end, followW, absFromParaX)) {
        breakBeforeTab();
        return;
      }
      // Empty line, or a target the marks could still reach: cannot advance
      // backwards; contribute no width but keep the segment so the
      // line-height reflects the ptab's font.
      tabW = 0;
    }
    // WORD_KASHIDA_LINE_FIT reserves nothing for an aligned cell: a right or
    // centre positional tab and its cell are admitted against the band.
    const ptabLimit = tabCellIsAligned(seg, () => null) ? lineBandW(context) : availW();
    if (!context.fitsMeasuredWidth(breakerState.currentWidth + tabW, ptabLimit)) {
      if (breakerState.currentLine.length > 0) {
        breakBeforeTab();
        return;
      }
      tabW = 0;
    }
    seg.measuredWidth = tabW;
    addToLine(seg, tabW, seg.fontSize, tabAscent, tabDescent);
    // §17.3.3.23 selects the reference target independently of paragraph
    // indents. Library policy limits allocation to the actual paragraph/float
    // band: a fitting cell stays aligned, and all other cells use normal breaks.
    if (tabCellIsAligned(seg, () => null)
      && context.fitsMeasuredWidth(breakerState.currentWidth + followW, ptabLimit)) {
      commitAlignedTabCell(context);
    }
    return;
  }
  // ECMA-376 §17.3.1.37 / §17.15.1.25 — resolve the next stop in TEXT-MARGIN
  // coordinates (the same origin as custom stops): the current pen position is
  // `absFromParaX + tabOriginPx`, custom stops are `pos * scale`, and the
  // automatic grid interval is `defaultTabPt * scale`. Mixing paraX and margin
  // coordinates is what diverged leading-tab rows from labeled ones; computing
  // both in margin space and converting back keeps them aligned.
  const curMarginPx = absFromParaX + tabOriginPx;
  const customStopsPx = tabStops.map((t) => ({
    pos: t.pos * scale,
    alignment: t.alignment,
    leader: t.leader,
  }));
  const stop = nextLineTabStop(curMarginPx, customStopsPx, defaultTabPt * scale,
    lineOrigin, displacedFrame);
  seg.resolvedAlignment = stop?.alignment ?? 'left';
  // Convert the chosen margin-space stop back to paraX-relative px.
  const stopParaX = stop ? stop.pos - tabOriginPx : absFromParaX;
  // Right/center/decimal tab: place the tab + its trailing content (up to the next
  // tab / line end) so the content ends at / centers on the stop. This is what
  // makes TOC "heading …… page" lines work. Automatic stops returned by
  // nextTabStop are left-aligned, so they fall through to the left-tab path below.
  const alignmentRole = stop ? tabAlignmentRole(stop.alignment) : 'leading';
  if (stop && tabCellIsAligned(seg, () => stop)) {
    const stopX = stopParaX;
    seg.leader = stop.leader;
    const following = tabFollowingMetrics();
    const alignmentWidth =
      alignmentRole === 'center'
        ? following.totalWidth / 2
        : alignmentRole === 'decimal'
          ? (following.decimalPrefixWidth ?? following.totalWidth)
          : following.totalWidth;
    let tabW = stopX - absFromParaX - alignmentWidth;
    if (tabW <= 0) tabW = 0;
    // Stop coordinates are margin-relative (§17.3.1.37): a fitting cell keeps
    // that allocation on an unnarrowed line, past an authored right indent.
    // Otherwise the gap and cell are limited to the actual paragraph/float band.
    // WORD_KASHIDA_LINE_FIT reserves nothing for an aligned cell: it is
    // admitted against the band, while text before the tab keeps the fit width.
    const cellAvail = alignedTabCellAvailW(context);
    const fitsAligned = context.fitsMeasuredWidth(breakerState.currentWidth + tabW + following.totalWidth, cellAvail);
    let cellLimit = fitsAligned ? cellAvail : availW();
    seg.marginAllocation = cellLimit > lineBandW(context)
      && breakerState.currentWidth + tabW + following.totalWidth > lineBandW(context);
    if (!context.fitsMeasuredWidth(breakerState.currentWidth + tabW + following.totalWidth, cellLimit)) {
      if (narrowed && tabW > 0 && overflowsWindowWhole()) {
        // WORD_TAB_DISPLACED_READING_FRAME: before mode 15 the displaced cell
        // keeps its stop-aligned place past the float window or the margin.
        seg.measuredWidth = tabW;
        addToLine(seg, tabW, seg.fontSize, tabAscent, tabDescent);
        commitAlignedTabCell(context);
        return;
      }
      if (alignedCellEndsAtTab(context)
        || (alignmentRole === 'decimal' && !alignedCellHasDecimalSeparator(context))) {
        // Outside the WORD_ALIGNED_TAB_CELL_FIT_BACK scope (see
        // alignedCellEndsAtTab; a decimal cell without a separator was not
        // measured either): the gap keeps its stop-aligned allocation and
        // the cell wraps at its ordinary opportunities, as before the rule.
        if (breakerState.currentWidth + tabW > cellLimit) {
          if (breakerState.currentLine.length > 0) {
            breakBeforeTab();
            return;
          }
          tabW = 0;
        }
      } else {
        // WORD_ALIGNED_TAB_CELL_FIT_BACK: fit the cell with no gap; retained
        // paint gives the gap the room the line leaves, up to the aligned gap.
        if (tabW > 0) seg.alignedGapLimit = tabW;
        tabW = 0;
        // WORD_KASHIDA_LINE_FIT reserves nothing for an aligned cell: fitted
        // back with no gap, the cell is admitted against the band, as the
        // bidi path admits it (#2060).
        if (lineFitReduced(context)
          && context.fitsMeasuredWidth(breakerState.currentWidth + following.totalWidth, lineBandW(context))) {
          cellLimit = lineBandW(context);
        } else if (tabFollowingUnitOverflows(context, 0)) {
          breakBeforeTab();
          return;
        }
      }
    }
    seg.measuredWidth = tabW;
    addToLine(seg, tabW, seg.fontSize, tabAscent, tabDescent);
    // Keep an aligned cell atomic only when it fits its band. Oversized cells
    // return to the iterator at their ordinary break sites.
    if (context.fitsMeasuredWidth(breakerState.currentWidth + following.totalWidth, cellLimit)) {
      commitAlignedTabCell(context);
    }
    return;
  }

  // Left-aligned tab (custom 'left'/'bar'/'clear' or an automatic stop): the
  // pen moves to the stop's paraX. nextTabStop already applied the §17.15.1.25
  // "after all custom stops" automatic grid, so there is no separate fallback.
  let tabWidth = stopParaX - absFromParaX;
  if (stop) seg.leader = stop.leader;
  // ECMA-376 §§17.3.1.37–38: an unavailable stop breaks the line. Library
  // containment policy also applies to float-displaced targets. On an empty
  // line an out-of-band tab contributes no gap, so its cell can use the normal
  // fitting path rather than retrying an unreachable target forever.
  // A list label's separator tab (`LayoutSegSource.listLabel`) has no width
  // at a line start, and a stop at the line end does not fit it either.
  const listLabelTab = seg.listLabel !== undefined;
  if (listLabelTab && breakerState.currentLine.length === 0) {
    // Collapsed, it adds no metrics to the body's line either.
    seg.measuredWidth = 0;
    addToLine(seg, 0, 0, 0, 0);
    return;
  } else if (!fitsLineWidth(breakerState.currentWidth + tabWidth, availW())
    || (listLabelTab && breakerState.currentWidth + tabWidth >= availW())) {
    if (narrowed && overflowsWindowWhole()) {
      // WORD_TAB_DISPLACED_READING_FRAME: before mode 15 the tab keeps its
      // displaced stop past the float window, and its complete cell with it.
      tabWidth = Math.max(0, tabWidth);
      seg.measuredWidth = tabWidth;
      addToLine(seg, tabWidth, seg.fontSize, tabAscent, tabDescent);
      commitAlignedTabCell(context);
      return;
    }
    if (breakerState.currentLine.length > 0) {
      breakBeforeTab();
      return;
    }
    tabWidth = 0;
  }
  tabWidth = Math.max(0, tabWidth);
  // A list label's separator tab is not glued to the body's first unit: that
  // unit is split inside the word on the label's line instead (see above).
  if (!listLabelTab && tabFollowingUnitOverflows(context, tabWidth)) {
    breakBeforeTab();
    return;
  }
  seg.measuredWidth = tabWidth;
  addToLine(seg, tabWidth, seg.fontSize, tabAscent, tabDescent);
  return;
}

/** The first character of the next queued text, or `undefined` when no text
 * segment follows (a tab, drawing or break starts no text). Empty pieces are
 * skipped. */
function queuedFollowingCharacter(context: BreakOpportunityIteratorContext, segment?: LayoutSeg): string | undefined {
  const unread = segment === undefined ? null : unreadFollowingCharacter(segment);
  if (unread !== null) return unread;
  for (const follower of context.breakerState.queue) {
    if (!('text' in follower)) return undefined;
    if (follower.text.length > 0) return String.fromCodePoint(follower.text.codePointAt(0)!);
  }
  return undefined;
}

interface TextFitFrame {
  readonly s: LayoutTextSeg;
  readonly w: number;
  readonly h: number;
  readonly asc: number;
  readonly desc: number;
  readonly wForFit: number;
  /** `w` as it would be placed on the line (prospectiveSnapAdvance), the
   * width `wForFit` is fitted from. */
  readonly prospectiveWidth: number;
  readonly paragraphFinalIdeographicSpaceTail: boolean;
  readonly admitsTrailingOverflowPunctuation: boolean | undefined;
}

/**
 * WORD_COMPRESSED_SPACE_LINE_FIT decides on the paragraph's joined character
 * sequence, not on source runs. When admitted text ends exactly at a run seam
 * that the joined text does not break at — a kinsoku line-end/line-start pair
 * across the seam (§17.15.1.58-.60), a non-starter or word continuation that
 * segmentation marks `joinPrev`/`hardJoinPrev`, or a word without break
 * opportunities continuing in the next run — the following text up to the
 * joined sequence's next legal break joins the candidate. Bounded by the
 * appended characters.
 */
function mixedSeamCandidate(
  context: BreakOpportunityIteratorContext,
  segment: LayoutTextSeg,
  text: string,
  fitWidth: number,
): MixedSpaceCandidate {
  const pieces: { segment: LayoutTextSeg; text: string }[] = [{ segment, text }];
  // Unread text of an overlong source goes on after `segment`
  // (overlong-window.ts): the candidate, already wider than a line, ends here.
  if (text !== segment.text || text.length === 0 || text.endsWith(' ') || holdsUnreadText(segment)) return { pieces, fitWidth };
  const { kinsoku, strAdvance } = context;
  const pairIllegal = (previous: string, next: string): boolean => kinsoku.enabled && (
    kinsoku.lineEndForbidden.has(previous.codePointAt(0)!) ||
    kinsoku.lineStartForbidden.has(next.codePointAt(0)!)
  );
  let previous = [...text].at(-1)!;
  let width = fitWidth;
  for (const follower of context.breakerState.queue) {
    if (!('text' in follower) || follower.text.length === 0) break;
    const characters = [...follower.text];
    const breakable = breaksBetweenCharacters(follower);
    let take = 0;
    let complete = false;
    while (take < characters.length) {
      const character = characters[take]!;
      if (character === ' ') {
        while (take < characters.length && characters[take] === ' ') take += 1;
        complete = true;
        break;
      }
      const illegal = take === 0
        ? follower.joinPrev === true || follower.hardJoinPrev === true || pairIllegal(previous, character)
        : !breakable || pairIllegal(previous, character);
      if (!illegal) {
        complete = true;
        break;
      }
      previous = character;
      take += 1;
    }
    if (take > 0) {
      const piece = characters.slice(0, take).join('');
      pieces.push({ segment: follower, text: piece });
      const visible = piece.replace(/ +$/u, '');
      if (visible.length > 0) width += strAdvance(follower, visible);
    }
    if (complete || take < characters.length) break;
  }
  return { pieces, fitWidth: width };
}

/** WORD_COMPRESSED_SPACE_LINE_FIT admission of a whole segment. */
function fitMixedSpaces(
  context: BreakOpportunityIteratorContext,
  segment: LayoutTextSeg,
  fitWidth: number,
): boolean {
  if (!mixedCandidateMayShrink(context.breakerState, segment.text, segment)) return false;
  const required = context.mixedSpaceRequirement(
    mixedSeamCandidate(context, segment, segment.text, fitWidth),
  );
  if (required === undefined) return false;
  if (required > 0) context.markMixedSpacesCompressed();
  return true;
}

/** Whole-word admission at a CJK boundary precedes any ordinary hyphen
 * fallback. Evaluate at the word's origin, before a formatting prefix is placed. */
function prefersWholeWordAtScriptBoundary(context: BreakOpportunityIteratorContext, s: LayoutTextSeg): boolean {
  const previous = context.breakerState.currentLine.at(-1);
  const previousChar = previous && 'text' in previous ? [...previous.text].at(-1) : undefined;
  return s.hyperlink?.kind !== 'external' && previousChar !== undefined
    && hasCJKBreakOpportunity(previousChar) && !breaksBetweenCharacters(s);
}

/** A pre-flush (an atomic group or a SEA chunk moved to a fresh line) can
 * leave a segment fitted with its WORD_EAST_ASIAN_AUTO_SPACE gap at a line
 * start; release the gap before the line-start fit. */
function settleLineStartAutoSpace(
  context: BreakOpportunityIteratorContext,
  frame: TextFitFrame,
): TextFitFrame {
  const { s } = frame;
  if (s.autoSpaceBeforePt === undefined || lineEndsWithText(context.breakerState.currentLine)) {
    return frame;
  }
  const leading = leadingAutoSpacePx(context, s);
  s.autoSpaceLeadingPx = 0;
  return leading === 0 ? frame : {
    ...frame, w: frame.w - leading, wForFit: frame.wForFit - leading, prospectiveWidth: frame.prospectiveWidth - leading,
  };
}

/** A pre-flush can likewise leave a segment fitted with its
 * WORD_KERNED_SPACE_PAIRS pair at a line start, where it has no predecessor. */
function settleLineStartKernedSpacePair(
  context: BreakOpportunityIteratorContext,
  frame: TextFitFrame,
): TextFitFrame {
  const pair = frame.s.leadingWordBoundaryPx ?? 0;
  if (pair === 0 || lineEndsWithText(context.breakerState.currentLine)) return frame;
  frame.s.leadingWordBoundaryPx = undefined;
  return { ...frame, w: frame.w - pair, wForFit: frame.wForFit - pair };
}

/** For a unit wider than the full band, the narrowed/vertically displaced
 * observation is mode-15 only. The separately measured full-band case applies in every mode. Compare the
 * physical query origin so an ordinary later line is not mistaken for a
 * line a float pushed down. */
function overlongAnchorLineInScope(context: BreakOpportunityIteratorContext, unitWidth: number): boolean {
  if (!context.wrapCtx?.preservePre15AnchorLine
    || context.fitsMeasuredWidth(unitWidth, context.maxWidth)) return true;
  const { breakerState } = context;
  return breakerState.lineXOffset === 0 && breakerState.lineMaxWidth === context.maxWidth
    && (breakerState.gapTransaction === null
      || breakerState.currentLineTopY === breakerState.gapTransaction.requestTopY);
}

/** WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND for a whole candidate unit
 * (one segment, or a joined group of pieces): the overflow its admission
 * leaves for the line's marks, 0 when it fits, undefined when refused or
 * when no mark on the line can compress.
 *
 * Admission reads exactly the text the fit measured: each piece's measured
 * text (a prefix of its segment for a joined group), less a hanging U+0020
 * suffix the fit width left out. */
function onDemandUnitOverflow(
  context: BreakOpportunityIteratorContext,
  pieces: readonly Readonly<{ segment: LayoutSeg; text: string }>[],
  unitWidth: number,
): number | undefined {
  const { breakerState, availW, strAdvance, scale } = context;
  const holdsMark = (segment: LayoutSeg, length: number): boolean => 'text' in segment
    && (segment.punctuationCompressionCapacities ?? []).some((entry) => entry.end <= length);
  // The unit's own pieces may hold the paragraph's first mark.
  if (context.widthPolicy !== 'bounded' || (!breakerState.punctuationMarksSeen
    && !pieces.some((piece) => holdsMark(piece.segment, piece.text.length)))) return undefined;
  const last = pieces.at(-1);
  if (last === undefined || !('text' in last.segment) || last.text.length === 0) return undefined;
  if (!breakerState.currentLine.some((item) => holdsMark(item, 'text' in item ? item.text.length : 0))
    && !pieces.some((piece) => holdsMark(piece.segment, piece.text.length))) return undefined;
  const overflow = breakerState.currentWidth + unitWidth - availW();
  if (!(overflow > 0)) return 0;
  const visible = pieces.map((piece) => ({ ...piece }));
  const fullWidth = pieces.reduce((sum, piece) => sum + ('text' in piece.segment ? strAdvance(piece.segment, piece.text) : 0), 0);
  if (unitWidth < fullWidth - 1e-6) {
    while (visible.length > 0) {
      const piece = visible.at(-1)!;
      const text = piece.text.replace(/ +$/u, '');
      if (text.length > 0 || !('text' in piece.segment)) {
        piece.text = text;
        break;
      }
      visible.pop();
    }
  }
  const lineFacts = onDemandLineFacts(breakerState.currentLine, scale, context.characterGrid);
  let { capacity, marks, cells } = lineFacts;
  const lastItem = breakerState.currentLine.at(-1);
  let lastText = lastItem !== undefined && 'text' in lastItem ? lastItem.text : '';
  let afterText = lastText.length > 0;
  for (const piece of visible) {
    if (!('text' in piece.segment)) {
      if (isTabBoundary(piece.segment)) {
        capacity = 0;
        marks = 0;
      }
      cells += 1;
      afterText = false;
      lastText = '';
      continue;
    }
    if (piece.text.length === 0) continue;
    const facts = onDemandPrefixFacts(piece.segment, scale, afterText, context.characterGrid,
      trailingLatinWordStart(lastText) !== undefined)(piece.text.length);
    capacity += facts.capacity;
    marks += facts.marks;
    cells += facts.cells;
    afterText = true;
    lastText = piece.text;
  }
  // The candidate cell is the unit's last grapheme, or the whole Latin word
  // that ends it, across formatting seams within the unit and back into the
  // line (punctuation-on-demand.ts).
  type Item = Parameters<typeof onDemandLineFacts>[0][number];
  const items = [...breakerState.currentLine, ...visible.map((piece) => piece.segment)] as Item[];
  const texts = [...breakerState.currentLine.map(() => undefined), ...visible.map((piece) => piece.text)];
  return wordJustifiedPunctuationCompressionAdmits({
    overflow,
    capacity,
    marks,
    cells,
    cell: onDemandCandidateCellPx(items, strAdvance, texts),
  }) ? overflow : undefined;
}

function recordOnDemandUnit(
  context: BreakOpportunityIteratorContext,
  pieces: readonly Readonly<{ segment: LayoutSeg; text: string }>[],
  unitWidth: number,
): boolean {
  const overflow = onDemandUnitOverflow(context, pieces, unitWidth);
  if (overflow === undefined) return false;
  context.breakerState.punctuationCompressionPx = Math.max(context.breakerState.punctuationCompressionPx, overflow);
  return true;
}

/** WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND for a fixed-width unit that
 * overflows the line, a fitText region or an inline object: one more cell,
 * and itself the candidate cell p; it lends nothing. Records the admitted
 * overflow. */
function recordOnDemandFixedUnit(context: BreakOpportunityIteratorContext, unitWidth: number): boolean {
  const { breakerState, availW, scale } = context;
  if (context.widthPolicy !== 'bounded' || !breakerState.punctuationMarksSeen) return false;
  const overflow = breakerState.currentWidth + unitWidth - availW();
  const { capacity, marks, cells } = onDemandLineFacts(breakerState.currentLine, scale, context.characterGrid);
  if (!(overflow > 0) || !wordJustifiedPunctuationCompressionAdmits({
    overflow, capacity, marks, cells: cells + 1, cell: unitWidth,
  })) return false;
  breakerState.punctuationCompressionPx = Math.max(breakerState.punctuationCompressionPx, overflow);
  return true;
}

/** WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND: a positional tab whose target
 * the pen has passed is still found on this line (§17.3.3.23) when the pen,
 * and the cell after the tab, at their unconditional compression would
 * reach it. The tab then takes no width; the marks keep their natural cell
 * unless the line overflows. */
function positionalTabReachableOnDemand(
  context: BreakOpportunityIteratorContext,
  alignment: NonNullable<LayoutTabSeg['ptab']>['alignment'],
  start: number,
  end: number,
  followingWidth: number,
  pen: number,
): boolean {
  const { breakerState, scale } = context;
  const lineSettled = settledCompressionPx(breakerState.currentLine, scale);
  const followingSettled = settledCompressionPx(breakerState.queue, scale, true);
  if (lineSettled === 0 && followingSettled === 0) return false;
  return positionalTabTarget(alignment, start, end, followingWidth - followingSettled) >= pen - lineSettled - 1e-6;
}

function placeOrSplitText(context: BreakOpportunityIteratorContext, inputFrame: TextFitFrame): void {
  const frame = settleLineStartKernedSpacePair(context, settleLineStartAutoSpace(context, inputFrame));
  const {
    breakerState,
    flush,
    addToLine,
    availW,
    fitsMeasuredWidth,
    fitHomogeneousLatinSpaces,
    appendQueuedIdeographicSpaceSegment,
    emergencyTextSplit,
    strNaturalAdvance,
    explicitTextSplit,
    queueEmergencyTail,
  } = context;
  const {
    s,
    w,
    h,
    asc,
    desc,
    wForFit,
    admitsTrailingOverflowPunctuation,
  } = frame;
  if (placedUnitOf(s)) {
    placeRubyCell(context, frame);
    return;
  }
  // A window holds more ink than a line (overlong-window.ts); one that
  // fits all the same is read again longer, never admitted as the whole
  // segment it ends short of.
  if ((fitsMeasuredWidth(breakerState.currentWidth + wForFit, availW()) || admitsTrailingOverflowPunctuation)
    && requeueWiderWindow(context, s)) return;
  if (
    (fitsMeasuredWidth(breakerState.currentWidth + wForFit, availW()) &&
      breakerState.latinAppliedPerGap === 0) ||
    fitHomogeneousLatinSpaces(s, wForFit) ||
    fitMixedSpaces(context, s, wForFit) ||
    fitsMeasuredWidth(breakerState.currentWidth + wForFit, availW()) ||
    recordOnDemandUnit(context, [{ segment: s, text: s.text }], wForFit)
  ) {
    // Fits on current line as-is
    s.measuredWidth = w;
    addToLine(s, w, h, asc, desc);
    appendQueuedIdeographicSpaceSegment(s);
  } else if (admitsTrailingOverflowPunctuation) {
    s.measuredWidth = w;
    addToLine(s, w, h, asc, desc);
    appendQueuedIdeographicSpaceSegment(s);
  } else if (
    breaksBetweenCharacters(s) &&
    s.seaBreaks === undefined &&
    s.hardJoinPrev !== true
  ) {
    splitCjkOverflow(context, frame);
  } else if (s.seaBreaks !== undefined && s.hardJoinPrev !== true) {
    splitSeaOverflow(context, frame);
  } else if (breakerState.currentLine.length === 0
    || (s.listLabel === undefined && breakerState.currentWidth < availW()
      && breakerState.currentLine.every(isListLabelItem))
    || breakerState.currentLine.every(isInklessLineItem) && overlongAnchorLineInScope(context, wForFit)) {
    // `word-overlong-token-emergency-break`: for a single non-CJK token wider
    // than a full line, fit the widest character prefix (at least one
    // character), draw it, and re-queue the remainder. Segments are already
    // space-delimited, so this cannot bypass an ordinary space opportunity.
    // The body's first unit on a line holding only a list label is fitted
    // the same way, in the width the label leaves.
    // WORD_OVERLONG_HEAD_AFTER_ANCHOR: an anchor character before the token
    // has no advance and stays with it, so a line holding only such items is
    // still the token's empty line (flushing it would leave an empty line).
    const room = availW() - breakerState.currentWidth;
    const semanticSplit = explicitTextSplit(s, room);
    const split = semanticSplit || emergencyTextSplit(s, room);
    // A window's end is no break: its unit may go on past it.
    if (split >= s.text.length && requeueWiderWindow(context, s)) return;
    // An explicit hyphen/URL opportunity is a legal break; any other split is forced,
    // and so is a retained prefix (even one whole grapheme) wider than the gap.
    if ((semanticSplit === 0 && split < s.text.length)
      || placedAdvanceExceeds(context, s, s.text.slice(0, split))) {
      context.forcedPlacement(context.minimalLegalTextWidth(s));
    }
    if (split >= s.text.length) {
      // The visible glyphs actually fit (only a trailing space pushed it over the
      // fit test) — place the word whole.
      s.measuredWidth = w;
      addToLine(s, w, h, asc, desc);
    } else {
      const prefix = s.text.slice(0, split);
      const pw = strNaturalAdvance(s, prefix);
      addToLine(
        {
          ...s,
          ...RESET_SLICED_TEXT_MEASUREMENT,
          text: prefix,
          measuredWidth: pw,
          ...slicedTextMetadata(s, 0, prefix.length),
        },
        pw,
        h,
        asc,
        desc,
      );
      queueEmergencyTail(s, split);
    }
  } else {
    // A prefix keeps the piece's leading seam pair (WORD_KERNED_SPACE_PAIRS),
    // which placement charges; admit it against the same remaining width.
    const leadingSeamPair = s.leadingWordBoundaryPx ?? 0;
    const semanticSplit = prefersWholeWordAtScriptBoundary(context, s)
      ? 0 : explicitTextSplit(s, availW() - breakerState.currentWidth - leadingSeamPair);
    if (semanticSplit > 0 && semanticSplit < s.text.length) {
      const prefix = s.text.slice(0, semanticSplit);
      const pw = strNaturalAdvance(s, prefix);
      addToLine(
        {
          ...s,
          ...RESET_SLICED_TEXT_MEASUREMENT,
          text: prefix,
          measuredWidth: pw,
          ...slicedTextMetadata(s, 0, prefix.length),
        },
        pw,
        h,
        asc,
        desc,
      );
      queueEmergencyTail(s, semanticSplit);
      return;
    }
    if (s.joinPrev) {
      // LB14 and the other UAX glue rules prohibit a line boundary at this
      // source seam. If the complete glued group is wider than the fresh
      // line, split this member at the widest legal grapheme boundary that
      // fits the actual remaining band. This bases the decision on the group
      // advance, not on the follower's standalone width.
      const remaining = availW() - breakerState.currentWidth - leadingSeamPair;
      // A seam between grapheme clusters of one word (a formatting seam) is
      // no break opportunity, but a word wider than the line breaks between
      // graphemes anyway, at this seam too when none of the member fits
      // (the whole-word rule of §17.3.1 has no break left to offer). Seams
      // inside a cluster, hard joins, a member led by a line-start-forbidden
      // character, fitText cells, tate-chu-yoko cells (set on one line
      // whole, §17.3.2.10) and a member that fits as placed keep the member
      // on the line.
      // WORD_KINSOKU_TABLES: a member led by a mark of the table whose first
      // grapheme does not fit pulls the end of the line down with it, as the
      // same character inside one run does (retractLeadingKinsoku). When
      // nothing on the line can move the member stays on the line, which the
      // paragraph's fallback to the established rules then decides
      // (paragraph-measure.ts).
      // The established rules have no such retraction and keep the leader
      // past the line end, with one exception: with overflowPunct off, a
      // member joined across a font slot after a CJK or South-East Asian
      // character that may begin a line pulls that character down with it,
      // as a mark the CJK path breaks does, where the two fit a line
      // together (the member is not cut on the next line instead). A Latin
      // word or a number before it is never cut for it: there (and after a
      // mark that may not begin a line, which would take the text before it
      // along) the leader stays.
      // FORMATTING_SEAM_NO_BREAK: a formatting slice is no member of its
      // own. It is placed as the rest of the one segment a single run holds
      // its piece in (`head`, where that begins on this line): kept past
      // the line end where that segment is (pieceStays: a glued leader
      // that begins at or past the line end stays whole), and cut by width
      // otherwise, whatever character leads the slice. One mark that ends
      // its piece at a line end still inside the band stays in a paragraph
      // that lets punctuation run past the text extent (§17.3.1.21
      // overflowPunct: one character), as a member of its own did before.
      const tableLeader = context.lineEdgeRules.lineStartForbidden.has(s.text.codePointAt(0) ?? -1);
      const tablesRetract = gluedMemberMayRetract(s, context.kinsoku);
      const piece = pieceHeadOnLine(breakerState.currentLine, s);
      const head = piece && breakerState.currentLine[piece.head] as LayoutTextSeg;
      const headLeads = head?.joinPrev === true && head.hardJoinPrev !== true
        && context.lineEdgeRules.lineStartForbidden.has(head.text.codePointAt(0) ?? -1);
      const pieceStays = headLeads && !(availW() - (breakerState.currentWidth - piece!.advance) > 0);
      const markStays = Boolean(context.overflowPunct) && tableLeader && !sliceGoesOn(breakerState.queue.peek())
        && fitsLineWidth(breakerState.currentWidth, availW())
        && !graphemeClusterOffsets(s.text).some((offset) => offset > 0 && offset < s.text.length);
      const sliceCut = !tablesRetract && s.continuesPiece === true && !markStays;
      // (A slice led by a forbidden character goes on with the leader its
      // piece begins with, where the line holds nothing else of the piece:
      // the character before that leader is the one to move.)
      const leaderGoesOn = headLeads && tableLeader && breakerState.currentLine.slice(piece!.head)
        .every((item) => [...(item as LayoutTextSeg).text]
          .every((character) => context.lineEdgeRules.lineStartForbidden.has(character.codePointAt(0)!)));
      const before = leaderGoesOn ? breakerState.currentLine.slice(0, piece!.head) : breakerState.currentLine;
      const lineEnd = lineEndCharacter(before);
      const lineEndCp = lineEnd?.codePointAt(0) ?? -1;
      const establishedRetract = !tablesRetract && !context.overflowPunct
        && s.hardJoinPrev !== true && (s.continuesPiece !== true || leaderGoesOn) && lineEnd !== undefined
        && (isCjkBreakChar(lineEndCp) || isDictionarySeaText(lineEnd) || isGraphemeFillText(lineEnd))
        && !context.kinsoku.lineStartForbidden.has(lineEndCp)
        // (Nor where the member ends in a character that may not end the
        // line it would then be on.)
        && (sliceGoesOn(breakerState.queue.peek())
          || !context.kinsoku.lineEndForbidden.has(lastCharacterOf(s.text.trimEnd())?.codePointAt(0) ?? -1))
        && fitsLineWidth(lastCharacterAdvance(context, before.at(-1) as LayoutTextSeg, lineEnd) + (leaderGoesOn ? piece!.advance : 0)
          + pieceAdvance(context, w, wholeLineMeasure(context)), wholeLineMeasure(context));
      if (tableLeader && (tablesRetract || establishedRetract)
        && placedAdvanceExceeds(context, s, forbiddenHead(s, context.lineEdgeRules)) && placedUnitOf(s) === undefined
        && s.fitTextRegionIndex === undefined && s.tateChuYoko !== true) {
        const retraction = context.retractCurrentLineForLeadingKinsoku(s);
        if (retraction.kind === 'retracted') {
          flush(undefined, false, retraction.tail.src);
          breakerState.queue.unshift(s);
          queueRetraction(breakerState.queue, retraction);
          return;
        }
      }
      const seamBreakable = s.breakBefore !== false && s.hardJoinPrev !== true
        && s.fitTextRegionIndex === undefined && s.tateChuYoko !== true
        && lineClusterContinuation(breakerState.currentLine, s) === 0
        && !(tableLeader && !sliceCut) && !pieceStays
        && placedAdvanceExceeds(context, s, s.text);
      // A hard-joined member (WORD_GLUE_CHARACTER_NO_BREAK, an authored
      // noBreakHyphen) of a unit wider than its line, none of whose
      // graphemes fits: the unit breaks at the line's last unprotected
      // grapheme boundary, never at the protected seam.
      if (s.hardJoinPrev === true && s.fitTextRegionIndex === undefined && s.tateChuYoko !== true
        && placedUnitOf(s) === undefined && lineClusterContinuation(breakerState.currentLine, s) === 0
        && placedAdvanceExceeds(context, s, s.text) && emergencyTextSplit(s, remaining, false) === 0) {
        const unitStart = joinedUnitStart(breakerState.currentLine);
        context.forcedPlacement(lineAdvanceFrom(breakerState.currentLine, unitStart) + context.minimalLegalTextWidth(s), unitStart);
        const retraction = context.retractToUnprotectedBoundary();
        if (retraction.kind === 'retracted') {
          flush(undefined, false, retraction.tail.src);
          breakerState.queue.unshift(s);
          queueRetraction(breakerState.queue, retraction);
          return;
        }
        // Every boundary back to the line's start is protected: a unit glued
        // by glue characters breaks at this seam rather than forcing a
        // grapheme past the band. An authored noBreakHyphen keeps its unit
        // whole past the band.
        if (breakerState.lineHasInk && glueSeam(breakerState.currentLine, s)) {
          // U+0020 hangs past a line end (unless lineEndSpaceCharged): a
          // space run leading the member ends this line rather than leading
          // the next.
          const spaces = lineEndSpaceCharged(context) ? 0 : /^ +/u.exec(s.text)?.[0].length ?? 0;
          if (spaces > 0 && spaces < s.text.length) {
            const head = s.text.slice(0, spaces);
            const width = strNaturalAdvance(s, head);
            addToLine({ ...s, ...RESET_SLICED_TEXT_MEASUREMENT, text: head, measuredWidth: width,
              ...slicedTextMetadata(s, 0, spaces) }, width, h, asc, desc);
            // The rest continues after the run (its source boundary too).
            queueEmergencyTail(s, spaces);
            flush(undefined, false, breakerState.queue.peek()!.src);
            return;
          }
          flush(undefined, false, s.src);
          breakerState.queue.unshift({ ...s, joinPrev: undefined, hardJoinPrev: undefined });
          return;
        }
      }
      // A glued member whose unit would fit a line, or that is glued through
      // a mark only WORD_KINSOKU_TABLES glue, moves its unit down with the
      // line's end (retractLeadingKinsoku) before it is cut as an overlong
      // unit: no Latin word is cut where the line has an earlier opportunity.
      if (gluedMemberMayRetract(s, context.kinsoku) && placedUnitOf(s) === undefined
        && s.fitTextRegionIndex === undefined && s.tateChuYoko !== true
        // (A line holding list labels keeps no admissions to retract.)
        && !breakerState.currentLine.some(isListLabelItem)) {
        const retraction = context.retractCurrentLineForLeadingKinsoku(s,
          { unitStart: joinedUnitStart(breakerState.currentLine) });
        if (retraction.kind === 'retracted') {
          flush(undefined, false, retraction.tail.src);
          breakerState.queue.unshift(s);
          queueRetraction(breakerState.queue, retraction);
          return;
        }
      }
      let split = emergencyTextSplit(s, remaining, !seamBreakable);
      // A line with nothing visible on it still takes a grapheme.
      if (split === 0 && seamBreakable && !(breakerState.currentWidth > 0)) split = emergencyTextSplit(s, remaining, true);
      if ((remaining > 0 || s.hardJoinPrev === true) && split >= s.text.length && requeueWiderWindow(context, s)) return;
      // Splitting a glued member, or letting it overflow, forces its unit.
      const retained = (remaining > 0 || s.hardJoinPrev === true) && split > 0 && split < s.text.length
        ? s.text.slice(0, split) : s.text;
      if (split < s.text.length || placedAdvanceExceeds(context, s, retained)) {
        const unitStart = joinedUnitStart(breakerState.currentLine);
        // The rejection reports the unit's visible advance: a member adding
        // no visible character leaves the line's whole space suffix out.
        const minimal = context.minimalLegalTextWidth(s);
        const suffix = minimal === 0 && !lineEndSpaceCharged(context)
          ? Math.min(lineTrailingSpaceSuffixWidth(breakerState.currentLine, context),
            lineAdvanceFrom(breakerState.currentLine, unitStart)) : 0;
        context.forcedPlacement(
          lineAdvanceFrom(breakerState.currentLine, unitStart) - suffix + minimal,
          unitStart,
        );
      }
      if (seamBreakable && split < s.text.length) {
        // The line ends at the split; the rest leads the next line, where it
        // is admitted afresh instead of measuring the joined chain again.
        // FORMATTING_SEAM_NO_BREAK: the rest of a formatting slice goes on
        // as ordinary text instead, as the rest of the one segment a single
        // run holds its piece in does (the top of this function), so the
        // line's end is still retracted for it; unless that segment is a
        // glued member cut the same way itself (its cut ends the line).
        if (split > 0) {
          const prefix = s.text.slice(0, split);
          const pw = strNaturalAdvance(s, prefix);
          addToLine(
            {
              ...s,
              ...RESET_SLICED_TEXT_MEASUREMENT,
              text: prefix,
              measuredWidth: pw,
              ...slicedTextMetadata(s, 0, prefix.length),
            },
            pw,
            h,
            asc,
            desc,
          );
        }
        if (s.continuesPiece !== true
          || (head?.joinPrev === true && head.hardJoinPrev !== true && head.breakBefore !== false && !headLeads)) {
          flush(undefined, false, advanceLineBoundary(s.src!, split));
        }
        queueEmergencyTail(s, split);
        return;
      }
      if ((remaining > 0 || s.hardJoinPrev === true) && split > 0 && split < s.text.length) {
        const prefix = s.text.slice(0, split);
        const pw = strNaturalAdvance(s, prefix);
        addToLine(
          {
            ...s,
            ...RESET_SLICED_TEXT_MEASUREMENT,
            text: prefix,
            measuredWidth: pw,
            ...slicedTextMetadata(s, 0, prefix.length),
          },
          pw,
          h,
          asc,
          desc,
        );
        queueEmergencyTail(s, split);
        return;
      }
      // A scalar span that continues the preceding grapheme (or another
      // explicitly glued piece) may overflow a pathological narrow line, but
      // it must never become a new line head and tear the cluster.
      s.measuredWidth = w;
      addToLine(s, w, h, asc, desc);
      return;
    }
    // WORD_TAB_GLUED_TO_FOLLOWING_TEXT: a line holding only ordinary tabs
    // offers no break before this token (a tab never ends a line ahead of its
    // text), so the token is broken by characters in the room behind the tab.
    // Positional tabs (§17.3.3.23) and words outside the measured scope
    // (wordTabGlueUnit) keep the fresh line.
    // A decimal cell without a separator is outside aligned fit-back's
    // measured scope. Its zero-width aligned gap must not let the ordinary
    // tab-glue emergency split erase the established tab-only leading line.
    // Word's LTR controls with consecutive decimal tabs, a hanging indent
    // and an unbroken Latin cell retain that line; cells with a separator
    // continue through the measured aligned fit-back path.
    // The cell after the tab, and the word glued to it, run on through the
    // unread text of an overlong source (a line holding only tabs takes
    // this branch once per cell).
    const tabsOnly = breakerState.currentLine.every((item) => 'isTab' in item && !item.ptab);
    const cellText = tabsOnly ? wholeOverlongRest(s) ?? s : s;
    const lastTab = breakerState.currentLine.at(-1);
    const unmeasuredDecimalFallback = lastTab !== undefined && 'isTab' in lastTab
      && lastTab.resolvedAlignment === 'decimal' && !cellText.text.includes('.')
      && !alignedCellHasDecimalSeparator(context);
    if (!unmeasuredDecimalFallback
      && tabsOnly && !glueLineNarrowed(context)
      && wordTabGlueUnit(cellText, breakerState.queue.peek(), context.characterGrid?.type === 'snapToChars', context.baseRtl)) {
      const remaining = availW() - breakerState.currentWidth;
      const split = emergencyTextSplit(s, remaining);
      if (split >= s.text.length && requeueWiderWindow(context, s)) return;
      if (split < s.text.length || placedAdvanceExceeds(context, s, s.text.slice(0, split))) {
        context.forcedPlacement(breakerState.currentWidth + context.minimalLegalTextWidth(s), 0);
      }
      if (split >= s.text.length) {
        s.measuredWidth = w;
        addToLine(s, w, h, asc, desc);
        return;
      }
      const prefix = s.text.slice(0, split);
      const pw = strNaturalAdvance(s, prefix);
      addToLine(
        {
          ...s,
          ...RESET_SLICED_TEXT_MEASUREMENT,
          text: prefix,
          measuredWidth: pw,
          ...slicedTextMetadata(s, 0, prefix.length),
        },
        pw,
        h,
        asc,
        desc,
      );
      queueEmergencyTail(s, split);
      return;
    }
    // Latin token does not fit on the current (non-empty) line: move it to a fresh
    // line and re-process. There it either fits, or — when it is wider than the
    // whole column — the empty-line branch above breaks it at the character level
    // (overflow-wrap). Re-queueing rather than force-adding is what lets that
    // over-long-word path run instead of letting the word spill the column.
    if (!endLineBefore(context, s, wForFit, undefined,
      () => ({ pieces: [{ segment: s, text: s.text }], width: frame.prospectiveWidth }))) breakerState.queue.unshift(s);
  }
}

/** WORD_TOP_LINE_PUNCTUATION_COMPRESSION: the text segment `s` about to be
 * fitted to a line that holds no ink yet decides, before it is fitted, how
 * much wider the measure of that line is (topLineAllowance; performAvailW,
 * wholeLineMeasure). The decision is kept for the line and drawn as decided
 * (performFlush). */
function decideLineStartCompression(context: BreakOpportunityIteratorContext, s: LayoutTextSeg): void {
  const { breakerState } = context;
  if (breakerState.lineHasInk) return;
  breakerState.lineStartCompressionPx = s.topLinePunct === true
    ? topLineAllowance(s, breakerState.queue, context) : 0;
}

/** The measure of a whole line, as the current line's decisions see it.
 * WORD_TOP_LINE_PUNCTUATION_COMPRESSION: a line led by a compressed mark is
 * laid out as in a measure wider by its half cell, and nothing else changes,
 * so its decisions about what a whole line holds see that measure too. */
/** Lookahead bound of a joined unit's admission: WINDOW_LINES of the widest
 * measure it is compared against, the band, the whole line (kinsoku
 * retraction) or the unnarrowed line (WORD_OVERLONG_HEAD_AFTER_ANCHOR). */
function joinedUnitInkBound(context: BreakOpportunityIteratorContext): number {
  return WINDOW_LINES * Math.max(context.availW(), wholeLineMeasure(context), context.maxWidth);
}

function wholeLineMeasure(context: BreakOpportunityIteratorContext): number {
  const { breakerState } = context;
  return lineFitWidth(context, breakerState.lineMaxWidth) + breakerState.lineStartCompressionPx;
}

/** End the current line before the text segment `s`, which moves to the
 * next line leading a unit `unitWidth` wide. §17.3.1.16: the line's
 * line-end-forbidden end (its trailing openers, whichever runs they are of)
 * moves with it when both fit a whole line. Returns true when content was
 * retracted: `s` is then queued again behind it, and the caller is done. */
function lineEndsForbidden(context: BreakOpportunityIteratorContext): boolean {
  if (!context.kinsoku.enabled) return false;
  const last = context.breakerState.currentLine.at(-1);
  if (last === undefined || !('text' in last) || typeof last.text !== 'string' || last.text.length === 0) return false;
  const end = Array.from(last.text.slice(-2)).at(-1)!.codePointAt(0);
  return end !== undefined && context.kinsoku.lineEndForbidden.has(end);
}

/** The width of the smallest legal line head of `s` as endLineBefore's
 * unit: under the tables with the WORD_KERNED_SPACE_PAIRS pair it takes with
 * the item ending the line, which moves down with any retracted end. */
function minimalLeadWidth(context: BreakOpportunityIteratorContext, s: LayoutTextSeg): number {
  const width = context.minimalLegalTextWidth(s);
  return perLanguageTables(context.kinsoku) ? width + kernedSpacePairAdvance(context, s, width) : width;
}

/** The smallest legal line head of `s`, `width` wide, as endLineBefore's
 * unit text. */
function minimalUnit(context: BreakOpportunityIteratorContext, s: LayoutTextSeg, width: number): () => UnitText {
  return () => ({ pieces: [{ segment: s, text: context.minimalLegalText(s) }], width });
}

/** `unitWidth`, `emergencyLeadWidth` and the unit text's width are the
 * unit's placement where it stands, after the item ending the line: with
 * the automatic gap and the WORD_KERNED_SPACE_PAIRS pair it takes there.
 * That item stays its predecessor when the line's end moves down, so the
 * line-start measure (KinsokuLine.lineStartAdvance) keeps them. */
function endLineBefore(
  context: BreakOpportunityIteratorContext,
  s: LayoutTextSeg,
  unitWidth: number,
  emergencyLeadWidth: number | undefined,
  /** The pieces of the unit `unitWidth` fits, with the width its caller
   * measured them before that fit. */
  unitText: () => UnitText,
): boolean {
  const { breakerState } = context;
  // `emergencyLeadWidth`: the unit may break after its first legal piece,
  // so the forbidden end also moves down when it fits beside that piece.
  // The moved text leads a whole continuation line; under the tables the
  // moved text and the unit are measured as that line's start
  // (KinsokuLine.lineStartAdvance).
  const tables = perLanguageTables(context.kinsoku);
  const nextLine = tables ? lineFitWidth(context, breakerState.lineMaxWidth) : wholeLineMeasure(context);
  const unit = { width: unitWidth, text: unitText };
  const emergencyLead = emergencyLeadWidth === undefined ? undefined
    : { width: emergencyLeadWidth, text: minimalUnit(context, s, emergencyLeadWidth) };
  const retraction = context.retractLineEndForbidden(s, (moved) => context.fitsMeasuredWidth(moved(unit), nextLine)
    || (emergencyLead !== undefined && context.fitsMeasuredWidth(moved(emergencyLead), nextLine)));
  // A forbidden end that cannot move (it is all the line holds) stays
  // beside the unit's emergency prefix rather than ending the line alone.
  if (emergencyLeadWidth !== undefined && retraction.kind !== 'retracted' && lineEndsForbidden(context)) return false;
  context.flush(undefined, false, retraction.kind === 'retracted' ? retraction.tail.src : s.src);
  if (retraction.kind !== 'retracted') {
    // `s` goes on to lead the fresh line without being processed again.
    decideLineStartCompression(context, s);
    return false;
  }
  breakerState.queue.unshift(s);
  queueRetraction(breakerState.queue, retraction);
  return true;
}

/** WORD_RUBY_ALIGN_PLACEMENT: a ruby cell (every piece of one ruby run, its
 * widening included, with any fitText region it shares a segment with:
 * placedUnitOf) is one indivisible unit, admitted by its whole advance,
 * so none of the CJK, SEA, hanging-punctuation or emergency split paths may
 * cut its base or charge less than its advance. A cell that does not fit
 * after content moves whole to a fresh line; on a line it would start, or
 * cannot leave, it overflows whole. */
function placeRubyCell(context: BreakOpportunityIteratorContext, frame: TextFitFrame): void {
  const { breakerState, flush, addToLine, availW, fitsMeasuredWidth } = context;
  const { s, w, h, asc, desc, wForFit } = frame;
  const unit = placedUnitOf(s)!;
  const admit = () => {
    s.measuredWidth = w;
    addToLine(s, w, h, asc, desc);
  };
  if ((s.placedUnitIndex ?? 0) > 0) {
    // A later member never starts a line: its unit's first member is placed,
    // within any overflow admitted for the whole unit.
    if (!fitsMeasuredWidth(breakerState.currentWidth + wForFit, availW() + breakerState.punctuationCompressionPx)) {
      const unitStart = joinedUnitStart(breakerState.currentLine);
      context.forcedPlacement(lineAdvanceFrom(breakerState.currentLine, unitStart) + wForFit, unitStart);
    }
    admit();
    return;
  }
  // The first member is admitted by the whole unit, its later members with
  // it, each allocated as placement will allocate it (prospectiveCellAdvance).
  const followers: LayoutTextSeg[] = [];
  for (const follower of breakerState.queue) {
    if (!('text' in follower) || placedUnitOf(follower) !== unit) break;
    followers.push(follower);
  }
  const pieces = [
    { segment: s, naturalPx: w },
    ...followers.map((follower) => ({ segment: follower, naturalPx: context.segNaturalAdvance(follower) })),
  ];
  const cellAdvance = context.prospectiveCellAdvance(pieces);
  const unitWidth = cellAdvance - (context.prospectiveSnapAdvance(s, w) - wForFit);
  // The cell as the line it would start places it.
  const cell = { width: unitWidth, text: () => ({ pieces, width: cellAdvance }) };
  if (fitsMeasuredWidth(breakerState.currentWidth + unitWidth, availW())
    || (breakerState.currentLine.length > 0 && recordOnDemandFixedUnit(context, unitWidth))) {
    admit();
    return;
  }
  const startsLine = breakerState.currentLine.length === 0
    || (s.listLabel === undefined && breakerState.currentWidth < availW()
      && breakerState.currentLine.every(isListLabelItem))
    || (breakerState.currentLine.every(isInklessLineItem) && overlongAnchorLineInScope(context, unitWidth));
  if (startsLine) {
    context.forcedPlacement(unitWidth);
    admit();
    return;
  }
  // §17.3.1.16. A cell led by a line-start-forbidden character pulls the
  // end of the line down with it (cross-run 追い出し) and, when nothing can
  // move, keeps its place past the line end, as the CJK overflow path keeps
  // a forbidden leader. Otherwise the line's line-end-forbidden end moves
  // with the cell when both fit a whole line. The cell itself is never split.
  const leaderForbidden = context.lineEdgeRules.enabled
    && context.lineEdgeRules.lineStartForbidden.has(s.text.codePointAt(0) ?? -1);
  const retraction = leaderForbidden ? context.retractCurrentLineForLeadingKinsoku(s, undefined, cell) : undefined;
  // Under the per-language tables the cell begins the next line where the
  // leader may begin it after all (retractLeadingKinsoku answers 'none'
  // after a text item): after U+0020 spaces the across-space table allows,
  // where no word can move with it. After an item that is not text (a tab,
  // an inline object) nothing is retracted and the cell keeps its place, as
  // a forbidden leader of a text segment does there.
  const last = breakerState.currentLine.at(-1);
  const afterObject = !(last !== undefined && 'text' in last);
  if (retraction && (retraction.kind !== 'none' || afterObject || !perLanguageTables(context.kinsoku))) {
    if (retraction.kind !== 'retracted') {
      const unitStart = joinedUnitStart(breakerState.currentLine);
      context.forcedPlacement(lineAdvanceFrom(breakerState.currentLine, unitStart) + unitWidth, unitStart);
      admit();
      return;
    }
    flush(undefined, false, retraction.tail.src);
    breakerState.queue.unshift(s);
    queueRetraction(breakerState.queue, retraction);
    return;
  }
  if (!endLineBefore(context, s, unitWidth, undefined, cell.text)) breakerState.queue.unshift(s);
}

/** §17.3.1.21 under the per-language tables: whether a mark at `split` of
 * `s` may hang after the content before it (the line and the segment's
 * prefix), and the punctuation compression that content then takes: none
 * where it may not, 0 where the line takes no more than it already did.
 * A mark may not hang where that content runs past the band after U+0020
 * spaces, which stop trailing once the mark follows them, or, under a
 * measured CjkClosingMarkHang policy with kinsoku on, after a mark that
 * already hangs. Without the second case a pair of closing marks at the
 * band would hang both, and the paragraph would fall back to the
 * established rules (paragraph-measure.ts). The band is the one the line is
 * set to: with the compression its admissions accepted, and, for the
 * spaces, with the compression of the line's marks that
 * WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND admits for the content before
 * them, which the line then takes (the commit records it, and the closed
 * line materializes it). */
function markHangCompression(
  context: BreakOpportunityIteratorContext, s: LayoutTextSeg, allChars: readonly string[], split: number,
): number | undefined {
  const { breakerState, availW } = context;
  const before = split > 0 ? allChars[split - 1] : lineEndCharacter(breakerState.currentLine);
  if (before === undefined || !perLanguageTables(context.kinsoku)) return 0;
  const head = allChars.slice(0, split).join('');
  const width = breakerState.currentWidth + context.strAdvance(s, head);
  if (before === ' ') {
    const needed = Math.max(0, width - availW() - breakerState.justifiedCompressionPx);
    if (fitsLineWidth(needed, breakerState.punctuationCompressionPx)) return 0;
    return spacesFitCompressedLine(context, s, head, width) ? needed : undefined;
  }
  return context.cjkClosingMarkHang !== undefined && context.kinsoku.enabled
    && wordIsOverflowPunctuation(before, s.eastAsiaLanguage, true)
    && !fitsLineWidth(width, availW() + breakerState.punctuationCompressionPx) ? undefined : 0;
}

/** WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND: whether the compression of
 * the marks on the line (and in `head`, the part of `s` before the mark)
 * admits the content before a mark, `width` wide with the U+0020 spaces it
 * ends with, inside the band. */
function spacesFitCompressedLine(
  context: BreakOpportunityIteratorContext, s: LayoutTextSeg, head: string, width: number,
): boolean {
  const { breakerState, availW, strAdvance, scale } = context;
  if (head.length > 0) return onDemandUnitOverflow(context, [{ segment: s, text: head }], strAdvance(s, head)) !== undefined;
  if (context.widthPolicy !== 'bounded' || !breakerState.punctuationMarksSeen) return false;
  const { capacity, marks, cells } = onDemandLineFacts(breakerState.currentLine, scale, context.characterGrid);
  return wordJustifiedPunctuationCompressionAdmits({
    overflow: width - availW(), capacity, marks, cells,
    cell: onDemandCandidateCellPx(breakerState.currentLine as Parameters<typeof onDemandLineFacts>[0], strAdvance),
  });
}

/** A CJK (or SEA) leader hard-joined to the text after it (an authored
 * noBreakHyphen, WORD_GLUE_CHARACTER_NO_BREAK) breaks between its own
 * characters as usual: only its text after its last break opportunity
 * belongs to the joined unit. When the unit does not fit beside the line's
 * content, the leader is cut there; its head is admitted as ordinary text and
 * its tail leads the unit, which moves whole. The opportunity is the last
 * grapheme boundary beside a CJK character (or a SEA break) that is neither
 * protected nor kinsoku-illegal. */
/** The hard seam before `s` is a glue seam (WORD_GLUE_CHARACTER_NO_BREAK):
 * a glue character or a space protected beside one meets it. */
function glueSeam(line: readonly LayoutSeg[], s: LayoutTextSeg): boolean {
  const last = line.at(-1);
  const before = last !== undefined && 'text' in last ? last.text.charCodeAt(last.text.length - 1) : NaN;
  const after = s.text.charCodeAt(0);
  return isWordGlueCodeUnit(after) || isWordGlueCodeUnit(before) || after === 0x20 || before === 0x20;
}

function splitBreakableLeaderOfHardUnit(
  context: BreakOpportunityIteratorContext,
  s: LayoutTextSeg,
  follower: LayoutTextSeg | undefined,
): boolean {
  const { breakerState, availW } = context;
  if (s.joinPrev || follower?.hardJoinPrev !== true || !breakerState.lineHasInk
    || placedUnitOf(s) !== undefined || s.fitTextRegionIndex !== undefined || s.tateChuYoko === true
    || !(s.seaBreaks?.length || breaksBetweenCharacters(s))) return false;
  const unit = measureJoinedTextUnit(s, breakerState.queue, context, context.segAdvance(s), 0, 0, false, 'whole-leader',
    joinedUnitInkBound(context));
  if (fitsLineWidth(breakerState.currentWidth + unit.width, availW())) return false;
  const protectedOffsets = protectedNoBreakOffsets(s);
  const rules = context.lineEdgeRules;
  const text = s.text;
  const endingAt = (offset: number): number => {
    const low = text.charCodeAt(offset - 1);
    return low >= 0xdc00 && low <= 0xdfff && offset >= 2 ? text.codePointAt(offset - 2)! : low;
  };
  const opportunities = s.seaBreaks ?? graphemeClusterOffsets(text).filter((offset) =>
    offset < text.length && (isCjkBreakChar(endingAt(offset)) || isCjkBreakChar(text.codePointAt(offset)!)));
  let cut = 0;
  for (let index = opportunities.length - 1; index >= 0 && cut === 0; index -= 1) {
    const offset = opportunities[index]!;
    if (offset <= 0 || offset >= text.length || protectedOffsets.has(offset)) continue;
    const after = text.codePointAt(offset)!;
    if (rules.enabled && (rules.lineStartForbidden.has(after) || rules.lineEndForbidden.has(endingAt(offset)))) continue;
    cut = offset;
  }
  if (cut === 0) return false;
  context.queueEmergencyTail(s, cut);
  breakerState.queue.unshift({ ...s, ...RESET_SLICED_TEXT_MEASUREMENT,
    text: text.slice(0, cut), ...slicedTextMetadata(s, 0, cut) });
  return true;
}

function prepareAtomicTextFit(
  context: BreakOpportunityIteratorContext,
  frame: {
    s: LayoutTextSeg;
    w: number;
    trailingSpaceW: number;
    sDictSea: boolean;
    fitWidthFor: (widthPx: number, trailingSpacePx: number, next: LayoutSeg | undefined, pieces?: readonly { readonly segment: LayoutSeg }[]) => number;
  },
): boolean {
  const { breakerState, flush, availW, segAdvance, strAdvance } = context;
  const { s, w, trailingSpaceW, sDictSea, fitWidthFor } = frame;
  const preferWholeWord = prefersWholeWordAtScriptBoundary(context, s);
  const follower = breakerState.queue.peek() as LayoutTextSeg | undefined;
  // A leader's own internal opportunity ends the admission unit. If its
  // full segment fits but the next legal follower prefix does not, select
  // that opportunity before placing the leader; otherwise the tail forces overflow.
  if (!preferWholeWord && s.explicitBreaks && follower?.joinPrev) {
    const whole = measureJoinedTextUnit(s, breakerState.queue, context, w, trailingSpaceW, 0, false, 'whole-leader',
      joinedUnitInkBound(context));
    const wholeFitWidth = fitWidthFor(whole.width, whole.trailingSpace, whole.next, whole.pieces);
    if (!fitsLineWidth(breakerState.currentWidth + wholeFitWidth, availW())
      && onDemandUnitOverflow(context, whole.pieces, wholeFitWidth) === undefined) {
      // The prefix keeps the leader's WORD_KERNED_SPACE_PAIRS seam pair.
      const split = context.explicitTextSplit(s,
        availW() - breakerState.currentWidth - (s.leadingWordBoundaryPx ?? 0));
      if (split > 0 && split < s.text.length) {
        context.queueEmergencyTail(s, split);
        breakerState.queue.unshift({ ...s, ...RESET_SLICED_TEXT_MEASUREMENT,
          text: s.text.slice(0, split), ...slicedTextMetadata(s, 0, split) });
        return true;
      }
      // None of the leader's authored breaks fits beside the line's ink, so
      // the line's last break is the one before the leader. The leader is
      // judged again at the fresh line's start, where one may fit, before
      // its joined unit is broken between graphemes.
      // §17.3.1.16: a line ending in a line-end-forbidden character keeps
      // it beside the unit's emergency prefix instead.
      if (split <= 0 && s.joinPrev !== true && breakerState.lineHasInk
        && !breakerState.currentLine.every(isListLabelItem)) {
        // §17.3.1.16: a line-end-forbidden end moves down when it fits
        // beside the leader's first legal piece, as the leader may break
        // there on the fresh line.
        if (endLineBefore(context, s, wholeFitWidth, minimalLeadWidth(context, s), () => whole)) return true;
        // A forbidden end that cannot move kept the line open: the leader
        // goes on to its emergency split beside it.
        if (breakerState.currentLine.length === 0) {
          s.leadingWordBoundaryPx = undefined;
          breakerState.queue.unshift(s);
          return true;
        }
      }
    }
  }
  // The body's first word on a line holding only a list label is fitted in
  // the room the label leaves (`LayoutSegSource.listLabel`), across its
  // formatting seams too.
  const listLabelOnlyLine = s.listLabel === undefined
    && breakerState.currentWidth < availW()
    && breakerState.currentLine.length > 0
    && breakerState.currentLine.every(isListLabelItem);
  if (splitBreakableLeaderOfHardUnit(context, s, follower)) return true;
  if (
    !s.joinPrev &&
    // A ruby cell is admitted whole by placeRubyCell.
    placedUnitOf(s) === undefined &&
    !listLabelOnlyLine &&
    breakerState.currentLine.length > 0 &&
    (follower?.joinPrev || preferWholeWord && follower?.explicitBreakBefore) &&
    ((breakerState.queue.peek() as LayoutTextSeg | undefined)?.hardJoinPrev === true ||
      !breaksBetweenCharacters(s)) &&
    // A SEA (Thai/Lao/Khmer) lead with usable word breaks is NOT atomic — the
    // run splits at a dictionary boundary (issue #797), mirroring the CJK gate.
    ((breakerState.queue.peek() as LayoutTextSeg | undefined)?.hardJoinPrev === true ||
      !(s.seaBreaks && s.seaBreaks.length > 0))
  ) {
    const group = measureJoinedTextUnit(s, breakerState.queue, context, w, trailingSpaceW, 0, false, preferWholeWord ? 'whole-word' : 'prefix',
      joinedUnitInkBound(context));
    const groupFitWidth = fitWidthFor(group.width, group.trailingSpace, group.next, group.pieces);
    // WORD_OVERLONG_HEAD_AFTER_ANCHOR: a line holding only inkless items
    // (anchor characters, mark metrics) is still the unit's empty line. The
    // rule is measured for Latin words only: a unit holding SEA dictionary
    // text keeps ending such a line first.
    const anchorOnlyLine = breakerState.currentLine.every(isInklessLineItem)
      && overlongAnchorLineInScope(context, groupFitWidth)
      && group.pieces.every((piece) => piece.segment.seaBreaks === undefined);
    if (
      !anchorOnlyLine &&
      !fitsLineWidth(breakerState.currentWidth + groupFitWidth, availW()) &&
      onDemandUnitOverflow(context, group.pieces, groupFitWidth) === undefined &&
      !joinedUnitEndHangs(context, group) &&
      // WORD_COMPRESSED_SPACE_LINE_FIT judges a joined unit as one candidate,
      // so a source-run seam inside it cannot change the decision.
      !(mixedCandidateMayShrink(breakerState, group.pieces.map((piece) => piece.text).join(''), group.pieces[0]?.segment)
        && context.mixedSpaceRequirement({ pieces: group.pieces, fitWidth: groupFitWidth }) !== undefined)
    ) {
      // A hard seam (an authored noBreakHyphen, glue) joins the unit, but an
      // overlong unit still breaks at its emergency boundaries, so a
      // line-end-forbidden end moves down beside the unit's first piece.
      const hardUnit = group.pieces.some((piece) => (piece.segment as LayoutTextSeg).hardJoinPrev === true);
      if (endLineBefore(context, s, groupFitWidth, hardUnit ? minimalLeadWidth(context, s) : undefined,
        () => group)) return true;
    }
  }

  // `word-dictionary-sea-atomic-chunk`: ECMA-376 prescribes no SEA
  // line-breaking algorithm. Treat dictionary boundaries inside a no-space
  // Thai/Lao/Khmer chunk as secondary opportunities: move a chunk that fits a
  // full line as a unit; only a full-line-overlong chunk breaks at dictionary
  // boundaries through the greedy SEA branch below.
  //
  // Judged only at chunk START: if the previously committed token is a text
  // segment glued to `s` (no trailing space), the whole chunk already passed
  // this judgment when its head was placed, so a mid-chunk segment never
  // needs it. The chunk spans `s` plus following queue segments while they
  // stay dictionary-SEA text glued without intervening spaces. Grapheme-fill
  // scripts (Myanmar/Tibetan) are excluded because their per-cluster path
  // fills the remaining width.
  if (
    sDictSea &&
    breakerState.currentLine.length > 0 &&
    (() => {
      const last = breakerState.currentLine[breakerState.currentLine.length - 1];
      return !('text' in last) || (last as LayoutTextSeg).text.endsWith(' ');
    })()
  ) {
    let chunkW = w;
    let chunkTrail = trailingSpaceW;
    const chunkTail: { segment: LayoutTextSeg }[] = [{ segment: s }];
    let next = breakerState.queue.peek();
    // Unread text of an overlong source follows `s` (overlong-window.ts).
    if (!s.text.endsWith(' ') && !holdsUnreadText(s)) {
      const following = breakerState.queue[Symbol.iterator]();
      for (let step = following.next(); !step.done; step = following.next()) {
        const f = step.value;
        next = f;
        if (!('text' in f) || (f as LayoutTextSeg).seaBreaks === undefined) break;
        if (!isDictionarySeaText((f as LayoutTextSeg).text)) break;
        const ft = f as LayoutTextSeg;
        const fw = segAdvance(ft);
        const fTrim = ft.text.replace(/ +$/, '');
        chunkW += fw;
        chunkTail.push({ segment: ft });
        chunkTrail = ft.text.endsWith(' ') ? fw - strAdvance(ft, fTrim) : 0;
        if (ft.text.endsWith(' ')) {
          next = following.next().value;
          break;
        } // a space ends the chunk
        next = undefined;
      }
    }
    const chunkWForFit = fitWidthFor(chunkW, chunkTrail, next, chunkTail);
    if (
      !fitsLineWidth(breakerState.currentWidth + chunkWForFit, availW()) &&
      fitsLineWidth(chunkWForFit, wholeLineMeasure(context))
    ) {
      if (endLineBefore(context, s, chunkWForFit, undefined,
        () => ({ pieces: chunkTail.map(({ segment }) => ({ segment, text: segment.text })), width: chunkW }))) return true;
    }
  }
  return false;
}

/** FORMATTING_SEAM_NO_BREAK: whether a joined unit fits by the mark that
 * ends it hanging, where the unit is the formatting slices of one in-run
 * piece: the one segment a single run holds them in hangs the mark
 * (trailingOverflowPunctuationHangs). A unit joined across a font slot or
 * by a pair rule is judged whole, as it is inside one run. */
function joinedUnitEndHangs(
  context: BreakOpportunityIteratorContext,
  group: ReturnType<typeof measureJoinedTextUnit>,
): boolean {
  const last = group.pieces.at(-1)!;
  if (group.slicesOfOnePiece !== true || last.text.length !== last.segment.text.length) return false;
  const before = group.pieces.at(-2)!;
  const next = group.next;
  return trailingOverflowPunctuationHangs(
    context, last.segment,
    context.breakerState.currentWidth + group.width - context.segAdvance(last.segment), true,
    () => lastCharacterOf(before.text),
    () => next !== undefined && next !== last.segment && 'text' in next && next.text.length > 0
      ? String.fromCodePoint(next.text.codePointAt(0)!) : undefined);
}

function splitCjkOverflow(context: BreakOpportunityIteratorContext, frame: TextFitFrame): void {
  const {
    breakerState,
    flush,
    addToLine,
    scale,
    characterGrid,
    availW,
    setMeasureFont,
    fontFamilyClasses,
    measurement,
    strAdvance,
    overflowPunct,
    appendQueuedIdeographicSpaceSegment,
    emergencyTextSplit,
    effectiveFontPx,
    ctx,
    verticalGlyphMeasurement,
    lineEdgeRules: kinsoku,
    strNaturalAdvance,
    retractCurrentLineForLeadingKinsoku,
    keepLeadingKinsokuWithCurrentLine,
  } = context;
  const {
    s,
    h,
    asc,
    desc,
    paragraphFinalIdeographicSpaceTail,
  } = frame;

  // CJK overflow: split at the maximum prefix that fits, re-queue the tail.
  // A segment that ALSO contains SEA (a mixed CJK+SEA `<w:cs/>` run) is routed
  // to the SEA branch below instead — its `seaBreaks` already merges the CJK
  // per-character opportunities with the SEA dictionary/transition ones
  // (issue #960), so both scripts break by their own rule from one offset set.
  const available = availW() - breakerState.currentWidth;
  let rawPrefix = '';
  const maximumIdeographicSpaceHang = paragraphFinalIdeographicSpaceTail
    ? wordIdeographicSpaceLineEndAllowanceCount(
        hasEastAsianVisiblePredecessor(s.text),
        s.paragraphFinalIdeographicSpaceCount ?? 0,
      )
    : Number.POSITIVE_INFINITY;
  if (available > 0) {
    const nonMonotoneAllocation =
      charSpacingDeltaPx(s, scale) < 0 || snapToCharsClass(s, characterGrid) === 'latin';
    if (nonMonotoneAllocation) {
      rawPrefix = s.text.slice(0, emergencyTextSplit(s, available, false));
    } else {
      setMeasureFont(
        buildFont(
          s.bold,
          s.italic,
          effectiveFontPx(s),
          s.fontFamily,
          fontFamilyClasses,
          s.fontRoute,
        ),
      );
      measurement.withSegmentKerning(s, () => {
        rawPrefix = fitCJKPrefix(
          ctx,
          s.text,
          available,
          segmentCharacterGridDeltaPx(s, characterGrid, scale),
          charScaleFactor(s),
          charSpacingDeltaPx(s, scale),
          s.verticalRun === true,
          verticalGlyphMeasurement,
          (prefix) => strAdvance(s, prefix),
          maximumIdeographicSpaceHang,
        );
      });
    }
  }
  // WORD_COMPRESSED_SPACE_LINE_FIT: a mixed line's U+0020 may shrink to admit
  // further characters of this run. Extend the natural prefix while the space
  // floors and the East Asian overflow limit admit it; kinsoku below may still
  // retract the break.
  //
  // Admission is monotone in the prefix length: a longer prefix needs at least
  // as much reduction, and its core (closing marks excluded) overflows at
  // least as far. The longest admitted prefix is therefore found by binary
  // search, measuring O(log n) prefixes; lines outside the rule's scope stop
  // at the O(1) gate before any candidate text is built.
  const allChars = [...s.text];
  const minSplit = breakerState.currentLine.length > 0 ? 0 : 1;
  // §17.3.1.16 over grapheme clusters (UAX #29): a character with its
  // combining marks or variation selector is one character of the retraction.
  // Counting code points would let it stop between a base and its mark, where
  // the source-protection step then moves the break to the cluster start
  // without the line edge being checked again. Text whose every code point
  // is a cluster of its own takes the code-point path unchanged.
  // A segment holds U+0020 only at its end (splitTextForLayout; spaces
  // beside glue break nothing), so a boundary inside it is never one across
  // spaces: the per-character tables decide it, as edgesForbidBreak
  // (kinsoku.ts) does there. The boundary at its end is the line's.
  const kinsokuSplit = (split: number, minimum: number): number => {
    if (split <= 0 || split >= allChars.length) return split;
    // Retraction only looks left and inspects the first scalar at the break.
    // Include that scalar so the window's end cannot invent a boundary at
    // the candidate (e.g. just before a variation selector).
    const window = allChars.slice(0, split + 1).join('');
    const clusterStarts = [0, ...graphemeClusterOffsets(window)];
    if (clusterStarts.length === split + 1) return kinsokuAdjustedSplit(allChars, split, kinsoku, minimum);
    const clusters = clusterStarts.map((start, index) => window.slice(start, clusterStarts[index + 1]));
    // The last cluster reaches into the lookahead scalar.
    const whole = clusters.length - 1;
    const codePointsBefore = [0];
    for (let index = 0; index < whole; index += 1) {
      codePointsBefore.push(codePointsBefore[index]! + [...clusters[index]!].length);
    }
    return codePointsBefore[kinsokuAdjustedSplit(clusters, whole, kinsoku, minimum)]!;
  };
  // The punctuation compression a prefix ending with a hanging mark makes
  // the line take (markHangCompression), by that prefix.
  const hangCompressions = new Map<string, number>();
  const proposedPrefixFor = (split: number, extensions: boolean): string => {
    let hangCompression: number | undefined;
    const hangingCandidate =
      extensions &&
      overflowPunct &&
      breakerState.gapTransaction?.endsAtExclusion !== true &&
      split < allChars.length &&
      // The admitted Japanese OFF class owns one extension from a fitting
      // prefix (§17.3.1.21), not another mark after an overfull queued tail.
      // Unmeasured/legacy policies retain their prior overflow behavior.
      (context.cjkClosingMarkHang !== 'one-from-fitting-prefix'
        || fitsLineWidth(breakerState.currentWidth, availW())) &&
      (breakerState.currentLine.length > 0 || split > 0) &&
      // §17.3.1.21: only the mark hangs. U+0020 spaces before it stop
      // trailing once it follows them, so they must fit inside the band with
      // the content before them (the marks' compression the line then takes
      // included); otherwise the line breaks as usual. Under a
      // measured policy with kinsoku on, no mark hangs after one already past
      // the band.
      (hangCompression = markHangCompression(context, s, allChars, split)) !== undefined &&
      // word-justification-punctuation-hang (the following character may
      // sit in a later queued segment).
      !wordCjkClosingMarkHangRefused(
        context.cjkClosingMarkHang,
        allChars[split]!,
        () => split + 1 < allChars.length ? allChars[split + 1] : queuedFollowingCharacter(context, s),
        context.kinsoku,
        s.verticalRun === true,
      );
    // The mark's own language range where the segment crosses language
    // ranges, resolved once; text without ranges reads the segment's facts.
    const markRange = hangingCandidate && s.languageRanges !== undefined
      ? segmentPunctuationRange(s, allChars.slice(0, split).join('').length) : undefined;
    const hangingSplit =
      hangingCandidate &&
      !wordLatinLineEndMarkStaysInside(overflowPunct, allChars[split]!,
        s.rtl === true ? undefined
          : split > 0 ? allChars[split - 1] : lineEndCharacter(breakerState.currentLine)) &&
      wordIsOverflowPunctuation(
        allChars[split],
        markRange ? markRange.langEastAsia : s.eastAsiaLanguage,
        s.overflowPunctuationEastAsianRun === true,
        s.script === 'ascii' || s.script === 'highAnsi',
        s.script === 'complexScript',
        markRange ? markRange.langBidi : s.overflowPunctuationBidiLanguage,
      )
        ? split + 1
        : null;
    const adjusted = hangingSplit ?? kinsokuSplit(split, minSplit);
    const proposedSplit = extensions
      ? extendThroughTrailingIdeographicSpaces(
          allChars,
          adjusted,
          paragraphFinalIdeographicSpaceTail && maximumIdeographicSpaceHang === 0
            ? 0
            : maximumIdeographicSpaceHang,
        )
      : adjusted;
    const proposedPrefix = allChars.slice(0, proposedSplit).join('').length;
    const prefix = s.text.slice(0, legalTextSplitAtOrBefore(s, proposedPrefix, minSplit > 0 ? 1 : 0));
    if (typeof hangingSplit === 'number' && (hangCompression ?? 0) > 0
      && prefix.length >= allChars.slice(0, hangingSplit).join('').length) {
      hangCompressions.set(prefix, hangCompression!);
    }
    return prefix;
  };
  let mixedSpaceExtended = false;
  const naturalRawSplit = [...rawPrefix].length;
  if (breakerState.currentLine.length > 0 && mixedCandidateMayShrink(breakerState, s.text, s)) {
    const characters = [...s.text];
    const admitted = (count: number): boolean => {
      const candidate = characters.slice(0, count).join('');
      return !candidate.endsWith(' ') && context.mixedSpaceRequirement(
        mixedSeamCandidate(context, s, candidate, strAdvance(s, candidate)),
      ) !== undefined;
    };
    // Galloping bound, then binary search: every measured prefix is at most
    // twice the admitted extension past the natural break.
    // Start from the natural break as the ordinary pipeline resolves it
    // (including its hanging allowances), so an allowance that needs no
    // reduction is not turned into one by a source-run seam.
    const naturalHead = [...proposedPrefixFor(naturalRawSplit, true)].length;
    let low = Math.max(naturalRawSplit, naturalHead);
    let high = characters.length;
    for (let step = 1; low + step <= characters.length; step *= 2) {
      if (!admitted(low + step)) {
        high = low + step - 1;
        break;
      }
      low += step;
    }
    while (low < high) {
      const middle = Math.ceil((low + high) / 2);
      if (admitted(middle)) low = middle;
      else high = middle - 1;
    }
    // Every shorter prefix is admitted too; keep the longest one that is also
    // a kinsoku-legal break inside this run, so the extension never relies on
    // kinsoku's unrestricted fallback (a seam before closing marks must
    // resolve exactly like the joined text, by cross-run retraction).
    const natural = Math.max(naturalRawSplit, naturalHead);
    const legal = (count: number): boolean => !kinsoku.enabled || count >= characters.length || (
      !kinsoku.lineStartForbidden.has(characters[count]!.codePointAt(0)!) &&
      !kinsoku.lineEndForbidden.has(characters[count - 1]!.codePointAt(0)!)
    );
    while (low > natural && !legal(low)) low -= 1;
    if (low > natural) {
      rawPrefix = characters.slice(0, low).join('');
      mixedSpaceExtended = true;
    }
  }
  // WORD_JUSTIFIED_INTERWORD_COMPRESSION: on a justified mode-15 line a CJK
  // prefix is admitted like a whole unit, by the line's compressible gaps
  // (U+0020 and WORD_EAST_ASIAN_AUTO_SPACE). Admission is monotone in the
  // prefix length (C grows; S and E do not), so the same bounded search applies.
  let justifiedExtended = false;
  // Only a line holding an automatic gap: other prefixes keep their
  // established natural CJK fit.
  if (!mixedSpaceExtended && breakerState.currentLine.length > 0 && justifiedCompressionApplies(context)
    && (leadingAutoSpacePx(context, s) > 0 || breakerState.currentLine.some((item) =>
      'text' in item && (item.autoSpaceLeadingPx ?? 0) > 0))) {
    const characters = [...s.text];
    const admitted = (count: number): boolean => {
      const candidate = characters.slice(0, count).join('');
      return !candidate.endsWith(' ') && justifiedPrefixCompression(context, s, candidate) !== undefined;
    };
    const natural = Math.max(naturalRawSplit, [...proposedPrefixFor(naturalRawSplit, true)].length);
    let low = natural;
    let high = characters.length;
    for (let step = 1; low + step <= characters.length; step *= 2) {
      if (!admitted(low + step)) {
        high = low + step - 1;
        break;
      }
      low += step;
    }
    while (low < high) {
      const middle = Math.ceil((low + high) / 2);
      if (admitted(middle)) low = middle;
      else high = middle - 1;
    }
    if (low > natural && low < characters.length) {
      rawPrefix = characters.slice(0, low).join('');
      justifiedExtended = true;
    }
  }
  // WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND: marks at their natural cell
  // may compress to keep further characters of this run. Admission grows
  // with the prefix (C grows, the capacity per mark does not keep pace), so
  // the same bounded search applies from the natural break.
  let punctuationExtendedTo: number | undefined;
  let punctuationHeadAdmitted: ((head: string) => boolean) | undefined;
  let punctuationOverflowOf: ((head: string) => number) | undefined;
  // The rule admits nothing without a mark: a line holding none, continued by
  // a segment holding none, skips the per-prefix setup.
  const lineFacts = !mixedSpaceExtended && !justifiedExtended && context.widthPolicy === 'bounded'
    && breakerState.punctuationMarksSeen
    ? onDemandLineFacts(breakerState.currentLine, scale, characterGrid) : undefined;
  if (lineFacts !== undefined
    && (lineFacts.marks > 0 || (s.punctuationCompressionCapacities?.length ?? 0) > 0)) {
    const characters = [...s.text];
    const lastItem = breakerState.currentLine.at(-1);
    const lastText = lastItem !== undefined && 'text' in lastItem ? lastItem.text : '';
    const afterLatinWord = trailingLatinWordStart(lastText) !== undefined;
    const prefixFacts = onDemandPrefixFacts(s, scale, lastText.length > 0, characterGrid, afterLatinWord);
    // A head that only continues the line's last Latin word extends that word
    // as the candidate cell, across the formatting seam.
    const lineWordPx = afterLatinWord
      ? onDemandCandidateCellPx(breakerState.currentLine as Parameters<typeof onDemandLineFacts>[0], strAdvance) : 0;
    const overflowOf = (head: string): number => breakerState.currentWidth + strAdvance(s, head) - availW();
    const admittedHead = (head: string): boolean => {
      if (head.length === 0) return true;
      const overflow = overflowOf(head);
      if (fitsLineWidth(breakerState.currentWidth + strAdvance(s, head), availW())) return true;
      const lastStart = trailingLatinWordStart(head) ?? graphemeClusterOffsets(head).at(-1) ?? 0;
      const facts = prefixFacts(head.length);
      return wordJustifiedPunctuationCompressionAdmits({
        overflow,
        capacity: lineFacts.capacity + facts.capacity,
        marks: lineFacts.marks + facts.marks,
        cells: lineFacts.cells + facts.cells,
        cell: strAdvance(s, head) - strAdvance(s, head.slice(0, lastStart))
          + (lastStart === 0 && trailingLatinWordStart(head) === 0 ? lineWordPx : 0),
      });
    };
    const admitted = (count: number): boolean => admittedHead(characters.slice(0, count).join(''));
    let low = naturalRawSplit;
    let high = characters.length;
    for (let step = 1; low + step <= characters.length; step *= 2) {
      if (!admitted(low + step)) {
        high = low + step - 1;
        break;
      }
      low += step;
    }
    while (low < high) {
      const middle = Math.ceil((low + high) / 2);
      if (admitted(middle)) low = middle;
      else high = middle - 1;
    }
    if (low > naturalRawSplit) {
      rawPrefix = characters.slice(0, low).join('');
      punctuationExtendedTo = low;
      punctuationHeadAdmitted = admittedHead;
      punctuationOverflowOf = overflowOf;
    }
  }
  // Apply kinsoku to the break position: retract leftwards so the tail
  // never begins with a 行頭禁則 char and the head never ends with a
  // 行末禁則 char (ECMA-376 §17.15.1.58–.60). When the current line
  // already has content, retracting to an empty prefix is allowed — the
  // whole run moves to the next (fresh) line, which is Word's 追い出し.
  // When the line is empty we keep at least one char (minSplit=1) so we
  // never lose forward progress.
  const rawSplit = [...rawPrefix].length;
  // ECMA-376 §17.3.1.21 permits one punctuation character beyond the
  // paragraph extents. The isolated compatibility projection resolves the
  // language-specific set and its precedence over kinsoku at this internal
  // CJK split.
  let prefix = proposedPrefixFor(rawSplit, true);
  if (mixedSpaceExtended) {
    // Every fit decision on a shrinking line goes through the one predicate:
    // the final head (after punctuation hanging and source
    // protection) must itself be admitted. Otherwise keep the checked
    // kinsoku-legal head, and failing that the natural break.
    const needsShrink = (head: string): boolean =>
      head.length > 0 && !fitsLineWidth(breakerState.currentWidth + strAdvance(s, head), availW());
    // The break after the head must be legal in the joined character sequence
    // (kinsoku pair with the next character, here or in a following run).
    const nextCharacter = (head: string): string | undefined => {
      if (head.length < s.text.length) return [...s.text.slice(head.length)][0];
      const unread = unreadFollowingCharacter(s);
      if (unread !== null) return unread;
      for (const follower of breakerState.queue) {
        if (!('text' in follower)) return undefined;
        if (follower.text.length > 0) return [...follower.text][0];
      }
      return undefined;
    };
    // The pass's spaced edges, as kinsokuLine (pass-operations.ts) reads them.
    const spaced = spacedKinsokuEdges(kinsoku,
      context.widthPolicy === 'bounded' && topLineAllowanceAvailable(context.wrapCtx));
    const legalBreakAfter = (head: string): boolean => {
      if (!kinsoku.enabled || head.length === 0) return true;
      const next = nextCharacter(head);
      if (next === undefined) return true;
      if (perLanguageTables(kinsoku)) return !textBreakForbidden(head, next.codePointAt(0), kinsoku, spaced);
      return !kinsoku.lineStartForbidden.has(next.codePointAt(0)!)
        && !kinsoku.lineEndForbidden.has([...head].at(-1)!.codePointAt(0)!);
    };
    const admittedHead = (head: string): boolean => !needsShrink(head) || (
      legalBreakAfter(head) &&
      context.mixedSpaceRequirement(mixedSeamCandidate(context, s, head, strAdvance(s, head))) !== undefined
    );
    if (!admittedHead(prefix)) {
      const checked = proposedPrefixFor(rawSplit, false);
      prefix = admittedHead(checked) ? checked : proposedPrefixFor(naturalRawSplit, true);
    }
    mixedSpaceExtended = needsShrink(prefix);
  }
  let justifiedOverflow = 0;
  if (justifiedExtended) {
    // The final head (after kinsoku and hanging) is itself admitted, or the
    // checked head, or the natural break.
    const overflowOf = (head: string): number | undefined =>
      head.length === 0 ? 0 : justifiedPrefixCompression(context, s, head);
    let overflow = overflowOf(prefix);
    if (overflow === undefined) {
      const checked = proposedPrefixFor(rawSplit, false);
      overflow = overflowOf(checked);
      prefix = overflow === undefined ? proposedPrefixFor(naturalRawSplit, true) : checked;
    }
    justifiedOverflow = overflow ?? 0;
  }
  let punctuationOverflow = 0;
  if (punctuationExtendedTo !== undefined) {
    // The final head (after kinsoku and hanging) is admitted by its part
    // inside the line: a closing mark hanging past the end takes no
    // compression. Otherwise the checked head, or the natural break.
    const inside = (head: string): string => [...head].length > punctuationExtendedTo!
      ? [...head].slice(0, punctuationExtendedTo).join('') : head;
    if (!punctuationHeadAdmitted!(inside(prefix))) {
      const checked = proposedPrefixFor(rawSplit, false);
      prefix = punctuationHeadAdmitted!(checked) ? checked : proposedPrefixFor(naturalRawSplit, true);
    }
    if ([...prefix].length > naturalRawSplit) {
      punctuationOverflow = Math.max(0, punctuationOverflowOf!(inside(prefix)));
    }
  }
  // A window's end is no break: the head's unit may go on past it.
  if (prefix.length >= s.text.length && requeueWiderWindow(context, s)) return;
  if (breakerState.currentLine.length === 0) {
    // minSplit keeps progress on an empty line even when no legal prefix
    // fits; that retained prefix is forced unless a legal one exists.
    const legalSplit = kinsokuSplit(rawSplit, 0);
    const legalUtf16 = allChars.slice(0, legalSplit).join('').length;
    if (legalTextSplitAtOrBefore(s, legalUtf16, 1) === 0 || placedAdvanceExceeds(context, s, prefix, punctuationOverflow)) {
      context.forcedPlacement(context.minimalLegalTextWidth(s));
    }
  }
  if (prefix.length > 0) {
    if (mixedSpaceExtended) {
      // The retained head overflows naturally and was admitted above.
      context.markMixedSpacesCompressed();
    }
    if (justifiedOverflow > 0) breakerState.justifiedCompressionPx = justifiedOverflow;
    // A mark hanging after spaces the marks' compression keeps inside the
    // band: the line takes that compression.
    punctuationOverflow = Math.max(punctuationOverflow, hangCompressions.get(prefix) ?? 0);
    if (punctuationOverflow > 0) breakerState.punctuationCompressionPx = punctuationOverflow;
    // Grid advance for the head piece — the same model as the line box / draw.
    const pw = strNaturalAdvance(s, prefix);
    const headSeg: LayoutTextSeg = {
      ...s,
      ...RESET_SLICED_TEXT_MEASUREMENT,
      text: prefix,
      measuredWidth: pw,
      ...slicedTextMetadata(s, 0, prefix.length),
    };
    addToLine(headSeg, pw, h, asc, desc);
    const tail = s.text.slice(prefix.length);
    if (tail) {
      breakerState.queue.unshift({
        ...s,
        ...RESET_SLICED_TEXT_MEASUREMENT,
        text: tail,
        ...slicedTextMetadata(s, prefix.length, s.text.length),
        measuredWidth: 0,
        src: advanceLineBoundary(s.src!, prefix.length),
      });
    } else {
      appendQueuedIdeographicSpaceSegment(s);
    }
  } else if (breakerState.currentLine.length > 0) {
    // No prefix of `s` fits. If `s` would lead the next line with a 行頭禁則
    // char, kinsokuAdjustedSplit can't fix it from within `s` (the offending
    // char is its first); pull trailing graphemes of the current line's last
    // text segment down so they lead the next line ahead of `s` — cross-run
    // 追い出し (§17.3.1.16). See retractLeadingKinsoku for the re-validating,
    // whitespace-guarded retraction point.
    const retraction = retractCurrentLineForLeadingKinsoku(s);
    if (retraction.kind === 'blocked') {
      // Keeping the forbidden leader overflows the line: force its unit.
      const unitStart = joinedUnitStart(breakerState.currentLine);
      context.forcedPlacement(
        lineAdvanceFrom(breakerState.currentLine, unitStart)
          + strAdvance(s, s.text.slice(0, graphemeClusterOffsets(s.text).find((offset) => offset > 0) ?? s.text.length)),
        unitStart,
      );
      keepLeadingKinsokuWithCurrentLine(s, h, asc, desc);
      return;
    }
    if (retraction.kind === 'retracted') {
      flush(undefined, false, retraction.tail.src);
      breakerState.queue.unshift(s);
      queueRetraction(breakerState.queue, retraction);
    } else {
      const minimal = minimalLeadWidth(context, s);
      if (!endLineBefore(context, s, minimal, undefined, minimalUnit(context, s, minimal))) breakerState.queue.unshift(s);
    }
  } else {
    // Empty line and not even one char fits — force-fit one char to guarantee progress
    const forcedChars = [...s.text];
    const forcedSplit =
      forcedChars.length > 0
        ? extendThroughTrailingIdeographicSpaces(
            forcedChars,
            1,
            s.paragraphFinalIdeographicSpaceTail === true
              ? wordIdeographicSpaceLineEndAllowanceCount(
                  EAST_ASIAN_RE.test(forcedChars[0] ?? ''),
                  s.paragraphFinalIdeographicSpaceCount ?? 0,
                )
              : Number.POSITIVE_INFINITY,
          )
        : 0;
    const forcedUtf16 = forcedChars.slice(0, forcedSplit).join('').length;
    const legalForcedUtf16 =
      legalTextSplitAtOrBefore(s, forcedUtf16) || emergencyTextSplit(s, availW(), true);
    const firstChar = s.text.slice(0, legalForcedUtf16);
    if (firstChar.length >= s.text.length && requeueWiderWindow(context, s)) return;
    if (firstChar) {
      const fw = strNaturalAdvance(s, firstChar);
      const headSeg: LayoutTextSeg = {
        ...s,
        ...RESET_SLICED_TEXT_MEASUREMENT,
        text: firstChar,
        measuredWidth: fw,
        ...slicedTextMetadata(s, 0, firstChar.length),
      };
      addToLine(headSeg, fw, h, asc, desc);
      const tail = s.text.slice(firstChar.length);
      if (tail) {
        breakerState.queue.unshift({
          ...s,
          ...RESET_SLICED_TEXT_MEASUREMENT,
          text: tail,
          ...slicedTextMetadata(s, firstChar.length, s.text.length),
          measuredWidth: 0,
          src: advanceLineBoundary(s.src!, firstChar.length),
        });
      } else {
        appendQueuedIdeographicSpaceSegment(s);
      }
    }
  }
}

function splitSeaOverflow(context: BreakOpportunityIteratorContext, frame: TextFitFrame): void {
  const {
    breakerState,
    flush,
    addToLine,
    scale,
    characterGrid,
    availW,
    strAdvance,
    emergencyTextSplit,
    strNaturalAdvance,
    retractCurrentLineForLeadingKinsoku,
    keepLeadingKinsokuWithCurrentLine,
  } = context;
  const {
    s: segment,
    h,
    asc,
    desc,
  } = frame;
  const s = segment as LayoutTextSeg & { seaBreaks: readonly number[] };

  // No-inter-word-space line wrap: Thai/Lao/Khmer dictionary words (#797) or
  // Myanmar/Tibetan grapheme clusters (#961). This ONE segment is a whole run;
  // break it only at a member of `s.seaBreaks` — the UNION (#960) of the
  // dictionary word (or grapheme-cluster) boundaries, the no-space SEA↔non-SEA
  // script transitions, and (for a mixed CJK+SEA `<w:cs/>` run) the CJK
  // per-character opportunities, already kinsoku-filtered by
  // `seaMixedBreakOffsets`. Entered for ANY such segment (even one with no
  // interior boundary — a single word/cluster wider than the column, or
  // Segmenter unavailable) so the emergency split below stays GRAPHEME-safe
  // instead of falling to the code-point path. Kinsoku 行頭/行末禁則 was applied
  // when the offsets were built (so a forbidden CJK char never heads/tails a
  // line); choosing an earlier legal offset is the only remaining adjustment,
  // which fitSeaWordPrefix already does. The run stays one contiguous draw per
  // line (measure==paint); the tail re-queues with its offsets rebased.
  const available = availW() - breakerState.currentWidth;
  const measureSub = (sub: string): number => strAdvance(s, sub);
  // Grapheme-fill runs (Myanmar/Tibetan) have DENSE offsets (one per cluster),
  // so use the monotone binary-search fit — a per-line full scan would be O(n²)
  // down a long run. A floored negative pitch is bisected too
  // (canBisectPrefixFit). Dictionary runs keep the full scan.
  const monotone =
    isGraphemeFillText(s.text) &&
    canBisectPrefixFit(s, characterGrid, scale) &&
    snapToCharsClass(s, characterGrid) !== 'latin';
  // fitSeaWordPrefix compares exactly; DOCX admits a fit within the line-fit
  // round-off slack (fitsLineWidth).
  const fitAvailable = available + LINE_FIT_EPSILON_PX;
  const split = fitSeaWordPrefix(s.text, s.seaBreaks, 0, fitAvailable, measureSub, monotone);
  if (split >= s.text.length && requeueWiderWindow(context, s)) return;
  if (split > 0 && breakerState.currentLine.length === 0
    && placedAdvanceExceeds(context, s, s.text.slice(0, split))) {
    context.forcedPlacement(context.minimalLegalTextWidth(s));
  }
  // FORMATTING_SEAM_NO_BREAK: a slice no part of fits goes on with a
  // dictionary word an earlier slice begins on this line, and that word
  // moves down with it from the dictionary break before it.
  const wordStart = split <= 0 && s.continuesPiece === true && s.joinPrev === true
    ? context.retractToDictionaryBreak(joinedUnitStart(breakerState.currentLine)) : { kind: 'none' as const };
  if (split > 0) {
    const prefix = s.text.slice(0, split);
    const pw = strNaturalAdvance(s, prefix);
    addToLine(
      {
        ...s,
        ...RESET_SLICED_TEXT_MEASUREMENT,
        text: prefix,
        measuredWidth: pw,
        ...slicedTextMetadata(s, 0, prefix.length),
      },
      pw,
      h,
      asc,
      desc,
    );
    const tail = s.text.slice(split);
    if (tail) {
      breakerState.queue.unshift({
        ...s,
        ...RESET_SLICED_TEXT_MEASUREMENT,
        text: tail,
        ...slicedTextMetadata(s, split, s.text.length),
        measuredWidth: 0,
        src: advanceLineBoundary(s.src!, split),
        seaBreaks: rebaseSeaBreaks(s.seaBreaks, split),
        // (The rest begins a dictionary word: it goes on with none.)
        continuesPiece: undefined,
      });
    }
  } else if (wordStart.kind === 'retracted') {
    flush(undefined, false, wordStart.tail.src);
    breakerState.queue.unshift(s);
    queueRetraction(breakerState.queue, wordStart);
  } else if (breakerState.currentLine.length > 0 && !goesOnWithOverlongWord(context, s, fitAvailable)) {
    // No whole word fits the remaining band — move the run to a fresh line and
    // re-process (Latin-word style). If `s` would then LEAD the next line with
    // a 行頭禁則 char (a mixed CJK+SEA run whose first glyph is a forbidden
    // leader — #960 routes it here, where the offset set cannot fix a
    // segment-initial char), pull trailing graphemes of the current line's
    // last text segment down so they lead ahead of `s` — the same cross-run
    // 追い出し (§17.3.1.16) the CJK branch does.
    const retraction = retractCurrentLineForLeadingKinsoku(s);
    if (retraction.kind === 'blocked') {
      // Keeping the forbidden leader overflows the line: force its unit.
      const unitStart = joinedUnitStart(breakerState.currentLine);
      context.forcedPlacement(
        lineAdvanceFrom(breakerState.currentLine, unitStart)
          + strAdvance(s, s.text.slice(0, graphemeClusterOffsets(s.text).find((offset) => offset > 0) ?? s.text.length)),
        unitStart,
      );
      keepLeadingKinsokuWithCurrentLine(s, h, asc, desc);
      return;
    }
    if (retraction.kind === 'retracted') {
      flush(undefined, false, retraction.tail.src);
      breakerState.queue.unshift(s);
      queueRetraction(breakerState.queue, retraction);
    } else {
      const minimal = minimalLeadWidth(context, s);
      if (!endLineBefore(context, s, minimal, undefined, minimalUnit(context, s, minimal))) breakerState.queue.unshift(s);
    }
  } else {
    // Empty line and the first dictionary word is wider than the whole
    // column: emergency GRAPHEME-safe split (a code-point split would tear a
    // base + tone/combining mark, both BMP). Guarantee ≥1 cluster of progress.
    // (Or the word began this line in an earlier formatting slice:
    // goesOnWithOverlongWord.)
    context.forcedPlacement(context.minimalLegalTextWidth(s));
    const firstWordEnd = s.seaBreaks[0] ?? s.text.length;
    const firstWord = s.text.slice(0, firstWordEnd);
    const graphemes = graphemeClusterOffsets(firstWord);
    let gsplit = fitSeaWordPrefix(firstWord, graphemes, 0, fitAvailable, measureSub, monotone);
    if (gsplit <= 0) gsplit = graphemes.length > 0 ? graphemes[0] : firstWord.length;
    gsplit = legalTextSplitAtOrBefore(s, gsplit) || emergencyTextSplit(s, available, true);
    if (gsplit >= s.text.length && requeueWiderWindow(context, s)) return;
    const prefix = s.text.slice(0, gsplit);
    const pw = strNaturalAdvance(s, prefix);
    addToLine(
      {
        ...s,
        ...RESET_SLICED_TEXT_MEASUREMENT,
        text: prefix,
        measuredWidth: pw,
        ...slicedTextMetadata(s, 0, prefix.length),
      },
      pw,
      h,
      asc,
      desc,
    );
    const tail = s.text.slice(gsplit);
    if (tail) {
      breakerState.queue.unshift({
        ...s,
        ...RESET_SLICED_TEXT_MEASUREMENT,
        text: tail,
        ...slicedTextMetadata(s, gsplit, s.text.length),
        measuredWidth: 0,
        src: advanceLineBoundary(s.src!, gsplit),
        seaBreaks: rebaseSeaBreaks(s.seaBreaks, gsplit),
      });
    }
  }
}

/** FORMATTING_SEAM_NO_BREAK: the formatting slice `s` goes on with a
 * dictionary word that leads the line in the slices before it (they are all
 * the line holds, and no dictionary break lies at the seam) and has room
 * for a grapheme of it: the word is wider than the line then, and its cut
 * falls where the width ends, as inside the one segment of a single run. */
function goesOnWithOverlongWord(
  context: BreakOpportunityIteratorContext, s: LayoutTextSeg & { seaBreaks: readonly number[] }, available: number,
): boolean {
  const line = context.breakerState.currentLine;
  if (s.continuesPiece !== true || s.joinPrev !== true) return false;
  // (The line is inside the band, so this reads no more than a line of text.)
  for (let index = line.length - 1; index >= 0; index -= 1) {
    const item = line[index]!;
    if (!('text' in item) || (index > 0 && item.continuesPiece !== true)) return false;
  }
  const first = graphemeClusterOffsets(s.text).find((offset) => offset > 0) ?? s.text.length;
  return context.strAdvance(s, s.text.slice(0, first)) <= available;
}

const MODE15_FINAL_SPACE_ALIGNMENTS = new Set(['left', 'start', 'center', 'right', 'end', 'lowKashida']);

/** WORD_MODE15_MIXED_DIRECTION_FINAL_SPACE: the width to charge on top of a
 * candidate that ends the paragraph's text (`last`, followed by `next` and the
 * rest of the queue), or undefined when the rule does not apply. The final
 * space may end `last` itself (0: its own advance stays charged) or follow it
 * in space-only items (their advance); zero-advance items after it do not end
 * the paragraph's text. A space-only candidate is judged with the word before
 * it, so it never wraps alone. */
function mode15FinalSpaceChargePx(
  context: Pick<BreakOpportunityIteratorContext, 'baseRtl' | 'bidiOrdering' | 'breakerState' | 'segAdvance'>,
  last: LayoutSeg,
  next: LayoutSeg | undefined,
): number | undefined {
  const policy = context.bidiOrdering;
  if (!policy || policy.lineEndJustificationBeforeMode15 !== false || policy.runDirectionUnauthored
    || !MODE15_FINAL_SPACE_ALIGNMENTS.has(policy.alignment ?? 'left')
    || !('text' in last) || last.text.trim() === '') return undefined;
  // Unread text of an overlong source follows a window (overlong-window.ts):
  // no final space follows it.
  if (next !== undefined && holdsUnreadText(next)) return undefined;
  let spaceOwner: LayoutTextSeg | undefined = last.text.endsWith(' ') ? last : undefined;
  let extraPx = 0;
  if (next !== undefined) {
    let started = false;
    for (const item of context.breakerState.queue) {
      if (!started) { if (item !== next) continue; started = true; }
      if ('text' in item && item.text !== '' && /^ +$/u.test(item.text)) {
        spaceOwner = item; extraPx += context.segAdvance(item);
      } else if (!isInklessLineItem(item)) return undefined;
    }
    if (!started) return undefined;
  }
  if (!spaceOwner || (spaceOwner.rtl === true) === context.baseRtl) return undefined;
  return extraPx;
}
