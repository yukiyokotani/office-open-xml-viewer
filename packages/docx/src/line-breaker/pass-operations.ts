import { shapeNativeSourceRequest } from './native-unit-contract.js';
import { materializeOnDemandCompression, onDemandLineEnd, onDemandLineFacts } from './punctuation-on-demand.js';
import { settleClosedPairs } from './closing-pair-advance.js';
import { isTopLineInkless, topLineAllowance, topLineAllowanceAvailable } from './top-line-punctuation.js';
import { holdsUnreadText, inkAdvance, wholeOverlongRest, WINDOW_LINES } from './overlong-window.js';
import { advanceLineBoundary } from './source-cursor.js';
import { segmentPunctuationRange, splitLineLanguageParts, splitLineParts, stretchSeaBreaks } from './language-parts.js';
import { lineLevelParts } from './level-parts.js';
import { uax14SeamJoins } from './segment-builder.js';
import { physicalDecimalAlignmentPoint } from './decimal-anchor.js';
import { tabLineOrderModel } from './tabs.js';
import { lineEndSpaceCharged, trailingSpaceSuffixWidth } from './atomic-units.js';
import { holdsEastAsianText, justifiedShares, justifiedSharesApply, mayBreakBetween } from './justified-shares.js';
import { textBreakOffsetAt, textBreakOffsets } from './text-break-window.js';
import { candidateUnit, lineGapModel, type GapSegment, type LineGapModel } from './line-gaps.js';
import { LineMeasurementAdapter } from './measurement-adapter.js';
import type { BreakClear } from '../types';
import {
  MATH_LEADING_EM,
  SYNTHETIC_ASCENT_EM,
  SYNTHETIC_DESCENT_EM,
  enumerateGaps,
  graphemeClusterOffsets,
  isCjkBreakChar,
  kinsokuAdjustedSplit,
  type LineGap,
} from '@silurus/ooxml-core';
import {
  prepareFloatWrap,
  computePreparedLineFloatWindow,
  classifyClearBreak,
  clearSidesFree,
  type ClearBreakAction,
  type PreparedFloatWrap,
} from '../float-layout.js';
import {
  LINE_SEARCH_Y_LIMIT_PT, lineGridAfter, lineSearchPitch, type LineSweepHints, type LineWindowAdmission,
} from '../layout/float-wrap.js';
import { calcEffectiveFontPx, EAST_ASIAN_RE, independentTextShapeRequest, sliceTextShapeRequest } from '../layout/text.js';
import {
  wordSnapToCharsEastAsianCellCount,
  wordJustifiedInterwordCompressionFactor,
  wordJustifiedCompressionExceedsCap,
  wordIsOverflowPunctuation,
  wordCjkClosingMarkHangRefused,
  wordLatinLineEndMarkStaysInside,
  lastCharacterOf,
  WORD_RUBY_LINE_ASCENT,
  wordVerticalSingleLinePx,
  wordRunVerticalAlignRaisePt,
  wordJustifiedLineShrink,
} from '../layout/line-compatibility.js';
import {
  type LayoutImageSeg,
  type LayoutMathSeg,
  type LayoutLine,
  type LayoutSeg,
  type LayoutTabSeg,
  type LayoutTextSeg,
  type SnapGridClusterCells,
  type LineBoundary,
  type RubyCellGeometry,
  type WrapLayoutCtx,
} from './model.js';
import {
  createLineBreakerState, isInklessLineItem, type GapTransaction, type GapWindow, type LatinLineGap, type SnapBlockState,
} from './break-queue.js';
import {
  commitMixedLineItem,
  createMixedSpaceState,
  performSettleMixedSpaces,
  lineEndMarkMayHang,
  textBeforeWordOverflows,
  type MixedSpaceCandidate,
  trailingSpaceCount,
  roomEverySpaceKeeps,
} from './mixed-space-fit.js';
import { applyBidiTabPostPass } from './tabs.js';
import { segmentsHaveRtl } from '../bidi-line.js';
import {
  eastAsianGridCountSinglePx,
  measuredLineMetrics,
  nativeCanvasLineRatio,
} from './line-metrics.js';
import {
  RESET_SLICED_TEXT_MEASUREMENT,
  charScaleFactor,
  leadingAutoSpacePx,
  segLetterSpacingPx,
  charSpacingDeltaPx,
  condensedSpacingMayFloor,
  canBisectPrefixFit,
  condensedUnitAdvancesPx,
  type CondensedAdvanceUnits,
  protectedNoBreakOffsets,
  hardJoinPrefixEnd,
  legalTextSplitAtOrBefore,
  segAdvanceWidth,
  effectiveCharacterSpacingPt,
  segmentCharacterGridDeltaPx,
  slicedPunctuationCompressions,
  slicedTextMetadata,
  snapToCharsAllocatedWidthPx,
  snapToCharsClass,
  widthBalanceSpaceAdjustmentForTextPt,
} from './advance.js';
import {
  buildFont,
  sameRouteFaces,
  segmentEastAsiaFloorSingleLinePx,
  segmentIntendedSingleLinePx,
} from './font-routes.js';
import { rubyAscentReservePx } from './ruby-metrics.js';
import { placedUnitOf, rubyBaseOffsetPx, rubyCellGeometry, rubyCellOf, rubyPieceWideningPx, rubyUsesVerticalLine, type RubyGuideFaceBox } from './ruby-cell.js';
import { captureLineAdmission, recordLineAdmission } from './line-admission.js';
import { fitCJKPrefix, fitsLineWidth, LINE_FIT_EPSILON_PX } from './fit-search.js';
import { rebaseSeaBreaks, breaksBetweenCharacters, hasCJKBreakOpportunity, isWordGlueCodeUnit } from './text-runs.js';
import {
  keepLeadingKinsoku,
  lineEndForbidden,
  perLanguageTables,
  type FollowingUnit,
  type MovedAdvance,
  movedLineAdvance,
  retractLeadingKinsoku,
  retractLineEndForbidden,
  spacedKinsokuEdges,
  retractToUnprotectedBoundary,
  type CrossRunKinsokuRetraction,
  type KinsokuLine,
} from './kinsoku.js';

import type { LineBreakerPassInput } from './pass-driver.js';

export interface PassOperationState extends LineBreakerPassInput {
  readonly lineEdgeRules: LineBreakerPassInput['kinsoku'];
  /** The paragraph's own first-line offset (`firstIndent` reads the body
   * offset a float window resolved for a numbered first line instead). */
  readonly paragraphFirstIndent: number;
  readonly reservePrefixWork: (utf16Units: number) => void;
  readonly breakerState: ReturnType<typeof createLineBreakerState>;
  readonly materializeLatinSpaceCompression: () => void;
  readonly snapPitchPx: number | null;
  readonly lineHeadRequirement: (boundary?: LineBoundary) => number;
  readonly startLine: (requirement?: number) => void;
  /** Report a forced placement of the unit starting at `unitStart` in the
   * current line; throws LineGapRejection inside a narrowed float gap. */
  readonly forcedPlacement: (requiredWidth: number, unitStart?: number) => void;
  /** Smallest legal line-head advance of a text segment under placement rules. */
  readonly minimalLegalTextWidth: (segment: LayoutTextSeg) => number;
  /** The text {@link minimalLegalTextWidth} measures. */
  readonly minimalLegalText: (segment: LayoutTextSeg) => string;
  readonly availW: () => number;
  readonly fitsMeasuredWidth: (used: number, available: number) => boolean;
  readonly bidiCustomStopsPx: {
    pos: number;
    alignment: 'left' | 'start' | 'center' | 'right' | 'end' | 'decimal' | 'bar' | 'clear' | 'num';
    leader: 'none' | 'dot' | 'hyphen' | 'underscore' | 'heavy' | 'middleDot';
  }[];
  readonly bidiIntervalPx: number;
  readonly flush: (forceHeight?: number, brTerminated?: boolean, nextStart?: LineBoundary) => void;
  readonly prospectiveSnapAdvance: (s: LayoutTextSeg, naturalWidth: number) => number;
  readonly prospectiveCellAdvance: (pieces: readonly Readonly<{ segment: LayoutTextSeg; naturalPx: number }>[]) => number;
  readonly addToLine: (
    s: LayoutTextSeg | LayoutImageSeg | LayoutMathSeg | LayoutTabSeg,
    w: number,
    h: number,
    asc: number,
    desc: number,
  ) => void;
  /** Join a metric-only marker's height to the current line (see
   * `LayoutImageSeg.markerMetric`). */
  readonly admitLineMetric: (s: LayoutImageSeg, h: number, asc: number) => void;
  readonly measurement: LineMeasurementAdapter;
  readonly effectiveFontPx: (s: LayoutTextSeg) => number;
  readonly measureText: (s: LayoutTextSeg, clusterGeometry?: boolean) => TextMetrics;
  readonly verticalInkExtra: (s: LayoutTextSeg, text: string, start?: number) => number;
  readonly setMeasureFont: (font: string) => void;
  readonly endBoundary: LineBoundary;
  readonly segNaturalAdvance: (s: LayoutTextSeg) => number;
  readonly standaloneSnapAdvance: (s: LayoutTextSeg, naturalWidth: number) => number;
  readonly segAdvance: (s: LayoutTextSeg) => number;
  readonly strNaturalAdvance: (
    s: LayoutTextSeg,
    text: string,
    retainTrailingPunctuationCompression?: boolean,
  ) => number;
  readonly eastAsianSnapCellCount: (s: LayoutTextSeg) => number;
  readonly strAdvance: (
    s: LayoutTextSeg,
    text: string,
    retainTrailingPunctuationCompression?: boolean,
  ) => number;
  /** Narrow the spaces of the line (WORD_LATIN_INTERWORD_XAVG_FLOOR) so that
   * `nextFitWidth`, which `next` begins, fits it. */
  readonly fitLatinSpaces: (next: LayoutTextSeg, nextFitWidth: number) => boolean;
  /** WORD_COMPRESSED_SPACE_LINE_FIT (mixed-script lines); see mixed-space-fit.ts. */
  readonly mixedSpaceRequirement: (candidate: MixedSpaceCandidate) => number | undefined;
  readonly markMixedSpacesCompressed: () => void;
  readonly textSegmentBox: (
    s: LayoutTextSeg,
  ) => Readonly<{ width: number; height: number; ascent: number; descent: number }>;
  readonly appendQueuedIdeographicSpaceSegment: (source: LayoutTextSeg) => void;
  /** Size an equation; its box is the line's. A tab measures the equations of
   * its cell before they are placed. */
  readonly measureMath: (
    seg: LayoutMathSeg, availablePx?: number,
  ) => Readonly<{ width: number; ascent: number; descent: number }>;
  readonly tabFollowWidth: (q: LayoutSeg) => number;
  readonly decimalAlignmentPoint: (
    segments: readonly LayoutSeg[],
  ) => Readonly<{ segmentIndex: number; charOffset: number }> | null;
  readonly decimalAlignmentPrefixWidth: (segments: readonly LayoutSeg[]) => number | undefined;
  readonly tabFollowingMetrics: (physicalDecimalTab?: LayoutTabSeg) => Readonly<{ totalWidth: number; trailingSpaceWidth: number; decimalPrefixWidth?: number; physicalDecimalOffset?: number }>;
  readonly emergencyTextSplit: (
    segment: LayoutTextSeg,
    available: number,
    forceAtLeastOne?: boolean,
  ) => number;
  readonly explicitTextSplit: (segment: LayoutTextSeg, available: number) => number;
  readonly queueEmergencyTail: (segment: LayoutTextSeg, split: number) => void;
  /** `gluedMember`: `next` is a glued member of the unit that starts at
   * line item `unitStart` (retractLeadingKinsoku). */
  readonly retractCurrentLineForLeadingKinsoku: (
    next: LayoutTextSeg, gluedMember?: { readonly unitStart: number }, nextUnit?: FollowingUnit,
  ) => CrossRunKinsokuRetraction;
  readonly retractToUnprotectedBoundary: () => CrossRunKinsokuRetraction;
  readonly retractLineEndForbidden: (
    next: LayoutTextSeg,
    admits: (moved: MovedAdvance) => boolean,
  ) => CrossRunKinsokuRetraction;
  readonly keepLeadingKinsokuWithCurrentLine: (
    segment: LayoutTextSeg,
    h: number,
    asc: number,
    desc: number,
  ) => boolean;
  readonly probeHeights: readonly number[] | null;
  readonly probeFloors: readonly number[] | null;
  readonly probeLeadings: readonly number[] | null;
  readonly preparedFloatWrap?: PreparedFloatWrap;
}

/** WORD_LATIN_INTERWORD_XAVG_FLOOR: a line with `piece` may still narrow its
 * spaces. Every gap has its own floor, so faces, sizes, spacing and scale may
 * differ; East Asian text puts the line under WORD_COMPRESSED_SPACE_LINE_FIT. */
export function latinSpacePieceEligible(piece: LayoutTextSeg): boolean {
  return piece.script !== 'eastAsia';
}

/** The line's last item, anchor characters and mark metrics aside: they have
 * no advance and no separator, so they neither form nor interrupt a gap. */
function lastPlacedItem(line: readonly LayoutSeg[]): LayoutSeg | undefined {
  let index = line.length - 1;
  while (index >= 0 && isInklessLineItem(line[index]!)) index -= 1;
  return line[index];
}

/** The gap the line ends with so far, whose room its next piece settles. */
function trailingLatinGap({ latinLineGaps, latinFirstGap, currentLine }: PassOperationState['breakerState']): LatinLineGap | undefined {
  return latinLineGaps.length > latinFirstGap && lastPlacedItem(currentLine) === latinLineGaps.at(-1)!.piece
    ? latinLineGaps.at(-1) : undefined;
}

/** WORD_LATIN_INTERWORD_XAVG_FLOOR: the U+0020 that end `piece` form a gap.
 * They follow a word, which may be runs of its own; beside a picture, a
 * formula, a tab or fitted text they keep their width. */
export function endsWithLatinGap(
  breakerState: PassOperationState['breakerState'], piece: LayoutTextSeg, trimmed: string,
): boolean {
  if (piece.latinSpaceCompressionEligible !== true || trimmed.includes(' ')) return false;
  if (trimmed.length > 0 || trailingLatinGap(breakerState) !== undefined) return true;
  const before = lastPlacedItem(breakerState.currentLine);
  return before !== undefined && 'text' in before && before.fitTextRegionIndex === undefined
    && /[^ ]$/u.test(before.text);
}

export function performMaterializeLatinSpaceCompression(operationState: PassOperationState): void {
  const { breakerState } = operationState;
  const { latinAppliedPx: appliedPx, latinAppliedGapCount: count, latinFirstGap } = breakerState;
  if (appliedPx > 0) {
    const gaps = breakerState.latinLineGaps.slice(latinFirstGap, count);
    const keptPx = roomEverySpaceKeeps(gaps, gaps.length, appliedPx);
    for (const { piece, roomPx, spaces } of gaps) {
      const compressionPx = Math.max(0, roomPx - keptPx * spaces);
      piece.measuredWidth -= compressionPx;
      piece.latinSpaceCompressionPx = compressionPx;
    }
  }
  breakerState.latinAppliedGapCount = 0;
  breakerState.latinAppliedPx = 0;
}

/** What the advance of `spaces` U+0020 holds over their floors
 * (WORD_LATIN_INTERWORD_XAVG_FLOOR); widened ones give nothing
 * (WORD_BALANCED_SPACE_CELL), whatever pair follows them. */
function latinSpaceOverFloorPx(
  operationState: PassOperationState, piece: LayoutTextSeg, spacePx: number, spaces: number,
): number {
  if (piece.widthBalanceSpaceSequence) return -Infinity;
  const { scale, characterGrid } = operationState;
  return spacePx - spaces * (
    calcEffectiveFontPx(piece, scale) * piece.latinSpaceFloorRatio! * charScaleFactor(piece)
    + segmentCharacterGridDeltaPx(piece, characterGrid, scale)
    + (effectiveCharacterSpacingPt(piece) + (piece.balancedRunSpacingPt ?? 0)) / 4 * scale
  );
}

/** What the gap gives up when `followingPairPx` is the pair of its last space
 * and `next`, the piece that follows it. */
const latinGapRoomPx = (gap: LatinLineGap, next: LayoutTextSeg, followingPairPx: number): number =>
  next.fitTextRegionIndex === undefined ? Math.max(0, gap.overFloorPx + followingPairPx) : 0;

/** WORD_KINSOKU_TABLES library policy: a line of a pass that may stop
 * (`kinsokuTablesStop`) is unsafe under the tables; its caller lays the
 * paragraph out with the established rules instead. */
export class KinsokuTablesUnsafeStop extends Error {
  constructor() {
    super('A line is unsafe under the kinsoku tables');
  }
}

/** The one that is thrown. It carries no data, and making an error records the
 * call stack, a measurable cost where a table of narrow columns stops once per
 * paragraph. */
const KINSOKU_TABLES_UNSAFE_STOP = /* @__PURE__ */ new KinsokuTablesUnsafeStop();

/**
 * WORD_FLOAT_GAP_FLOW (#1670): one physical line may be split into fragments,
 * one per free gap, filled in reading order. ECMA-376 §20.4.2.17–.19 permits
 * text on both sides of a square/tight/through object but does not say how a
 * line is partitioned. The registered rule selects the first gap in reading
 * order whose width admits the content placed there, then continues into
 * later gaps on the same baseline.
 *
 * Admission is a placement transaction, not a separate width predictor. A
 * fragment narrowed by an exclusion is filled by ordinary placement. If any
 * placement path would force content into it (an emergency split, an illegal
 * kinsoku split, or an advance past the fragment edge), the fragment rolls
 * back to its first placement and the search continues with a requirement
 * strictly larger than the rejected gap. A full paragraph band (no exclusion
 * narrows it) keeps the established forced-placement behavior, so progress is
 * guaranteed once a unit fits no narrowed gap.
 */
export class LineGapRejection extends Error {
  constructor(
    /** Lower bound of the forced unit's advance, from placement's own measurement. */
    readonly requiredWidth: number,
    /** Complete units precede the forced unit: end the fragment before it. */
    readonly stopBefore?: LineBoundary,
    /** The forced unit is an object, which no gap can break. */
    readonly object?: 'drawing' | 'math',
    /** {@link GapTransaction.tabHead} of a rejected leading tab. */
    readonly tabHead?: GapTransaction['tabHead'],
  ) {
    super('A narrowed float gap cannot admit the line-head unit');
    this.name = 'LineGapRejection';
  }
}

/** Seed requirement for a line head. Content needs no more than the solver's
 * numeric floor: placement decides admission. A mark-only head (no inline
 * content remains) keeps `word-empty-mark-float-side-gap`. */
export function performLineHeadRequirement(
  operationState: PassOperationState,
  boundary?: LineBoundary,
): number {
  const { wrapCtx, segs, breakerState, scale } = operationState;
  if (!wrapCtx) return 0;
  const start = boundary?.segIndex ?? 0;
  // Source boundaries must start directly at their index: walking the already
  // consumed prefix at every fragment would make long paragraphs quadratic.
  function* sourceCandidates(): IterableIterator<LayoutSeg> {
    for (let index = start; index < segs.length; index += 1) yield segs[index];
  }
  const candidates = boundary ? sourceCandidates() : breakerState.queue;
  let mark: LayoutTextSeg | undefined;
  for (const candidate of candidates) {
    if (('text' in candidate && !candidate.metricOnly && candidate.text.length > 0)
      || ('imagePath' in candidate && !candidate.anchor) || 'math' in candidate
      || 'isTab' in candidate || 'lineBreak' in candidate) return 0;
    if ('text' in candidate && candidate.metricOnly) mark ??= candidate;
  }
  if (boundary ? start >= segs.length : breakerState.queue.length === 0) return 0;
  return wrapCtx.paragraphMarkLineStartWidth ?? (mark ? mark.fontSize * scale : 0);
}

/** Smallest prefix placement may legally put at a line head: the first SEA
 * boundary, the first CJK split legal under kinsoku and protected ranges, the
 * first URL syntax opportunity, a hard seam's protected prefix, else the whole
 * segment (segments are already delimited at ordinary opportunities). Used
 * only as the lower bound reported when a narrowed gap rejects its head. */
export function performMinimalLegalTextWidth(
  operationState: PassOperationState,
  segment: LayoutTextSeg,
): number {
  return operationState.strAdvance(segment, minimalLegalTextPrefix(operationState, segment));
}

/** The prefix {@link performMinimalLegalTextWidth} measures. */
export function minimalLegalTextPrefix(operationState: PassOperationState, segment: LayoutTextSeg): string {
  const { lineEdgeRules: kinsoku } = operationState;
  const text = segment.text;
  let end = text.length;
  if (segment.fitTextRegionIndex === undefined && !rubyCellOf(segment) && !segment.tateChuYoko) {
    const protectedOffsets = protectedNoBreakOffsets(segment);
    if (segment.hardJoinPrev === true) {
      end = hardJoinPrefixEnd(segment) ?? text.length;
    } else if (segment.seaBreaks !== undefined) {
      end = segment.seaBreaks.find((offset) => offset > 0 && offset < text.length) ?? text.length;
    } else if (breaksBetweenCharacters(segment)) {
      const characters = [...text];
      for (let count = 1; count < characters.length; count += 1) {
        if (kinsokuAdjustedSplit(characters, count, kinsoku, 0) !== count) continue;
        const utf16 = characters.slice(0, count).join('').length;
        if (legalTextSplitAtOrBefore(segment, utf16, 1) === utf16) {
          end = utf16;
          break;
        }
      }
    } else {
      end = [...textBreakOffsets(segment.explicitBreaks)].find((offset) =>
        offset > 0 && offset < text.length && !protectedOffsets.has(offset)) ?? text.length;
    }
  }
  const prefix = text.slice(0, end);
  // The fit tests exclude a collapsible U+0020 suffix unless lineEndSpaceCharged
  // (wordWrap off, or the narrower mode-15 unmarked Arabic source-space class).
  return lineEndSpaceCharged(operationState) ? prefix : prefix.replace(/ +$/u, '');
}

/** §17.3.1.21: whether `mark`, at the offset `at` yields in `s`, may stand
 * past the end of the current line after `previous`. `next` yields the
 * character after it. Paragraph-edge hanging is no intrusion into a DrawingML
 * exclusion (§20.4.2.17): a narrowed float gap owns its full ink. */
export function markMayHang(
  context: Pick<PassOperationState, 'overflowPunct' | 'breakerState' | 'cjkClosingMarkHang' | 'kinsoku'>, s: LayoutTextSeg, mark: string, at: () => number,
  previous: string | undefined, next: () => string | undefined,
): boolean {
  return context.breakerState.gapTransaction?.endsAtExclusion !== true && markIsHangable(context, s, mark, at, previous, next);
}

/** `markMayHang` for a line end that is no exclusion, whatever the current
 * window ends at. */
function markIsHangable(
  context: Pick<PassOperationState, 'overflowPunct' | 'cjkClosingMarkHang' | 'kinsoku'>, s: LayoutTextSeg, mark: string, at: () => number,
  previous: string | undefined, next: () => string | undefined,
): boolean {
  const { overflowPunct } = context;
  if (!overflowPunct) return false;
  if (wordLatinLineEndMarkStaysInside(overflowPunct, mark, s.rtl === true ? undefined : previous)) return false;
  // The mark's own language range where the segment crosses language ranges;
  // text without ranges reads the segment's own facts, as before languages.
  const range = s.languageRanges === undefined ? undefined : segmentPunctuationRange(s, at());
  // `word-overflow-punctuation-latin-parent-run`: classify by the parent run.
  return wordIsOverflowPunctuation(
    mark,
    range ? range.langEastAsia : s.eastAsiaLanguage,
    s.overflowPunctuationEastAsianRun === true,
    s.script === 'ascii' || s.script === 'highAnsi',
    // (LibreOffice lets no mark of right-to-left text hang: LIBREOFFICE_PARAGRAPH_BIDI.)
    s.script === 'complexScript' && s.bidiSpan === undefined,
    range ? range.langBidi : s.overflowPunctuationBidiLanguage,
  )
    // word-justification-punctuation-hang, the following character taken
    // across queued segments.
    && !wordCjkClosingMarkHangRefused(context.cjkClosingMarkHang, mark, next, context.kinsoku, s.verticalRun === true);
}

/** §17.3.1.21 at a line head: the width break-time admission
 * (admitsTrailingOverflowPunctuation) needs for the queued head unit whose
 * minimal width is `head` in a window that may hang punctuation (one that
 * does not end at an exclusion): its minimal legal prefix less a trailing
 * overflow punctuation mark. `head` itself when the unit has no such mark. */
function hangingHeadWidth(operationState: PassOperationState, head: number): number {
  const { breakerState, overflowPunct } = operationState;
  if (!overflowPunct || operationState.cjkClosingMarkHang === 'none') return head;
  const items = breakerState.queue[Symbol.iterator]();
  let item = items.next();
  // As at break time, a lone mark may hang after any item already on the
  // line, a float anchor included.
  let precededByItem = breakerState.currentLine.length > 0;
  while (!item.done && isInklessLineItem(item.value)) { precededByItem = true; item = items.next(); }
  if (item.done || !('text' in item.value)) return head;
  // The head unit runs on across `joinPrev` seams while each piece's minimal
  // prefix is the whole piece (a word split across formatted runs).
  let segment: LayoutTextSeg = item.value;
  let prefix = minimalLegalTextPrefix(operationState, segment);
  let before = 0;
  // The character before this piece, across the joined pieces of the unit.
  let previousText: string | undefined;
  let count = [...prefix].length;
  // Unread text of an overlong source follows a window (overlong-window.ts).
  for (let next = items.next(); prefix === segment.text && !holdsUnreadText(segment) && !next.done
    && 'text' in next.value && next.value.joinPrev === true; next = items.next()) {
    before += operationState.strAdvance(segment, prefix);
    previousText = lastCharacterOf(prefix) ?? previousText;
    segment = next.value;
    prefix = minimalLegalTextPrefix(operationState, segment);
    count += [...prefix].length;
  }
  // Only a head whose rejection measured exactly this unit.
  if (Math.abs(before + operationState.strAdvance(segment, prefix) - head) > 1e-6) return head;
  // Break-time admission classifies the mark before any U+0020 the prefix
  // keeps for a right-to-left line.
  const characters = [...prefix.replace(/ +$/u, '')];
  count -= [...prefix].length - characters.length;
  const last = characters.at(-1);
  if ((count < 2 && !precededByItem) || last === undefined) return head;
  if (!markIsHangable(operationState, segment, last, () => characters.slice(0, -1).join('').length,
    characters.at(-2) ?? previousText ?? lineEndCharacter(breakerState.currentLine), () => undefined)) return head;
  return before + operationState.strAdvance(segment, characters.slice(0, -1).join(''));
}

/** The extents a floating object's anchor can give a line. */
function resetLineExtents({ breakerState }: PassOperationState): void {
  breakerState.lineAnchorMetrics = false;
  breakerState.lineTabMetrics = false;
  breakerState.lineSpaceMetrics = false;
  breakerState.lineHasContent = false;
  breakerState.lineHeight = 0;
  breakerState.lineAscent = 0;
  breakerState.lineDescent = 0;
  breakerState.lineSignedDescent = Number.NEGATIVE_INFINITY;
  breakerState.lineSignedAscent = Number.NEGATIVE_INFINITY;
  breakerState.lineUnmovedAscent = 0;
  breakerState.lineUnmovedDescent = 0;
  breakerState.lineIntendedSingle = 0;
  breakerState.lineGridCountSingle = 0;
  breakerState.lineLatinGridCountSingle = 0;
  breakerState.lineEastAsian = false;
}

/** Forgets the boxes of the line's items so far. */
function discardLineBoxes(operationState: PassOperationState): void {
  const { breakerState } = operationState;
  resetLineExtents(operationState);
  breakerState.lineVisibleAscent = breakerState.lineVisibleDescent = breakerState.lineVisibleIntendedSingle = 0;
}

/** Vertical allocation belongs to the physical line; only a failed gap
 * continuation opens a new line. Horizontal queue/fit state resets per gap. */
function resetPhysicalLineMetrics(operationState: PassOperationState): void {
  const { breakerState } = operationState;
  resetLineExtents(operationState);
  breakerState.lineHasInlinePicture = false;
  breakerState.lineHasEquation = false;
  breakerState.linePictureMarkSingle = 0;
  breakerState.lineObjectBaselineMinimum = 0;
  breakerState.lineObjectAdvanceMinimum = 0;
  breakerState.lineVisibleAscent = 0;
  breakerState.lineVisibleDescent = 0;
  breakerState.lineVisibleIntendedSingle = 0;
  breakerState.lineHasVisibleMetrics = false;
  breakerState.lineWrapAffected = false;
  breakerState.lineMarkerHeight = 0;
  breakerState.lineMarkerAscent = 0;
  breakerState.lineHasRuby = false;
  breakerState.positionReferencePt = undefined;
}

/** Exclusion probe band of a physical line. The initial pass measures without
 * exclusions. Afterwards every physical line is probed in the pass that
 * reaches it: a line the previous pass did not produce uses the last resolved
 * physical allocation, and the next pass replaces it with its own. With fixed
 * metrics, the result converges in three passes (measure, resolve, confirm)
 * regardless of how many physical lines or gaps exclusions create; varying
 * metrics retain the fail-closed pass guard. */
function physicalProbeHeight(probeHeights: readonly number[] | null, index: number): number | undefined {
  if (!probeHeights || probeHeights.length === 0) return undefined;
  return probeHeights[index] ?? probeHeights[probeHeights.length - 1];
}

/** The exclusion band a physical line's window is solved against: its probe
 * floor less any trailing grid leading the mode-15 rule leaves out
 * (WORD_GRID_LINE_CONTENT_FIT_ADMISSION). */
function windowProbeHeight(
  { probeFloors, probeLeadings }: Pick<PassOperationState, 'probeFloors' | 'probeLeadings'>,
  index: number,
): number | undefined {
  const probe = physicalProbeHeight(probeFloors, index);
  if (probe === undefined || !probeLeadings) return probe;
  const leading = probeLeadings[index] ?? 0;
  return leading > 0 && leading < probe ? probe - leading : probe;
}

function openPhysicalLine(operationState: PassOperationState): void {
  const { breakerState } = operationState;
  resetPhysicalLineMetrics(operationState);
  if (breakerState.lines.length > 0) breakerState.physicalLineIndex += 1;
}

const isMarginAllocatedTab = (segment: LayoutSeg): boolean => 'isTab' in segment && segment.marginAllocation === true;

/** Width between the paragraph's trailing indent and the text margin (zero
 * when a negative indent already reaches past the margin). */
function marginExtensionWidth({ marginRightPx, maxWidth }: PassOperationState): number {
  return Math.max(0, marginRightPx - maxWidth);
}

export function performStartLine(operationState: PassOperationState, requirement: number = 0): void {
  const { breakerState, maxWidth, wrapCtx, firstIndent, probeFloors } = operationState;

  breakerState.snapBlock = null;
  breakerState.lineXOffset = 0;
  breakerState.lineMaxWidth = maxWidth;
  breakerState.lineTabExtension = 0;
  breakerState.lineStartCompressionPx = 0;
  breakerState.lineWindowLeftPt = undefined;
  breakerState.lineWindowRightPt = undefined;
  breakerState.lineMarginExtension = marginExtensionWidth(operationState);
  breakerState.gapTransaction = null;
  const cursor = breakerState.fragmentCursor;
  breakerState.fragmentCursor = null;
  // A clear handed on by the previous line's break applies to this line
  // only (and not at all without an observed band).
  const clear = breakerState.pendingClear;
  breakerState.pendingClear = undefined;
  // Every gap of this physical line uses the same observed band. New gaps
  // are horizontal placements, so they need no additional convergence pass.
  // Without an observed band (first pass), the line is measured unconstrained.
  if (!wrapCtx || breakerState.regionExhausted
    || physicalProbeHeight(probeFloors, breakerState.physicalLineIndex) === undefined) {
    openPhysicalLine(operationState);
    return;
  }
  const transaction: GapTransaction = {
    cursor,
    requestTopY: breakerState.currentLineTopY,
    // A mark-only head's requirement is a band width (word-empty-mark-float-
    // side-gap), not a fitted advance, so it takes no WORD_KASHIDA_LINE_FIT
    // conversion.
    // WORD_NUMBERED_FIRST_LINE_GAP_FIT: a numbered first line's indent body
    // offset is no window floor: each window resolves its own marker body,
    // and placement (with its break-time admission) judges the window.
    requirement: requirement
      + (breakerState.isFirst && !wrapCtx.numberingFirstLine ? Math.max(0, firstIndent) : 0),
    window: null,
    narrowed: false,
    endsAtExclusion: false,
    snapshot: null,
    stopBefore: null,
    ...(clear ? { clear } : {}),
  };
  breakerState.gapTransaction = transaction;
  if (!cursor) openPhysicalLine(operationState);
  placeLineWindow(operationState, transaction, null);
}

/** Windows Word 16.0 controls (issue #1883: decimal, bullet, picture and long
 * markers; left/right/center lvlJc; tab/space/nothing suffixes; custom stops;
 * hanging, first-line and zero indents; 72-360pt floats on either side, distR
 * 0-30pt, RTL) show a numbered first line beside a float placed exactly like a
 * plain paragraph that starts with the marker text: the leading edge is
 * max(max(indent, wrap) + firstLine, wrap), the marker is aligned there and its
 * suffix tab advances to the paragraph's absolute stops (hanging stop, custom
 * stops, then default stops from the margin). Lines whose leading edge the
 * window leaves where the indents put it keep the precomputed body offset. */
function placeNumberingFirstLine(
  operationState: PassOperationState,
  numbering: NonNullable<WrapLayoutCtx['numberingFirstLine']>,
  hangingOffset: number,
): void {
  const { breakerState, baseRtl } = operationState;
  const placed = numberedFirstLineBody(
    operationState, numbering, hangingOffset, breakerState.lineXOffset, breakerState.lineMaxWidth,
  );
  if (!placed) {
    breakerState.firstIndentOverride = undefined;
    breakerState.numberingFirstLine = undefined;
    return;
  }
  const { windowEdge, leadingEdge, bodyIndent } = placed;
  // The breaker reads a line's window start as origin + min(0, first indent).
  // The body indent is never negative here, so re-anchor the origin at the
  // window's real leading edge (keeping its trailing edge) before charging it.
  if (!baseRtl) breakerState.lineXOffset += hangingOffset;
  breakerState.lineMaxWidth -= hangingOffset;
  breakerState.firstIndentOverride = bodyIndent - windowEdge;
  breakerState.numberingFirstLine = {
    leadingEdgePx: leadingEdge, bodyIndentPx: bodyIndent, lineStartOffsetPx: bodyIndent - windowEdge,
  };
}

/** Resource limit on the line-grid steps one line's WORD_KASHIDA_LINE_FIT
 * float search takes between the smaller and the larger of its two window
 * requirements (library policy, not an OOXML rule). Past it the line takes
 * the window the larger requirement found, which every kind admits, so a long
 * run of far-edge windows that each fail their own requirement costs a
 * bounded number of solver queries. */
export const KASHIDA_FLOAT_RETRY_STEP_LIMIT = 32;

/** The marker edge and body start (logical px from the leading indent) a
 * numbered first line takes in the window [xOffset, xOffset + lineMaxWidth]
 * (paragraph-band px, the hanging offset included as placement charges it),
 * or null when the window leaves the leading edge where the indents put it. */
function numberedFirstLineBody(
  operationState: Pick<PassOperationState, 'maxWidth' | 'baseRtl'>,
  numbering: NonNullable<WrapLayoutCtx['numberingFirstLine']>,
  hangingOffset: number,
  xOffset: number,
  lineMaxWidth: number,
): { windowEdge: number; leadingEdge: number; bodyIndent: number } | null {
  const { maxWidth, baseRtl } = operationState;
  const base = baseRtl ? maxWidth - (xOffset + lineMaxWidth) : xOffset;
  const windowEdge = base + hangingOffset;
  const authored = numbering.authoredFirstIndentPx;
  const leadingEdge = numbering.columnOriginInsetPx === undefined
    ? Math.max(Math.max(0, windowEdge) + authored, windowEdge)
    : windowEdge + numbering.columnOriginInsetPx + authored;
  if (numbering.columnOriginInsetPx === undefined && leadingEdge <= authored) return null;
  return { windowEdge, leadingEdge, bodyIndent: Math.max(leadingEdge, numbering.bodyIndentAt(leadingEdge)) };
}

/** WORD_NUMBERED_FIRST_LINE_GAP_FIT: the width a numbered first line's text
 * may fill after its marker body in a solver window (`xOffset` from the
 * expanded first-line band, `solverWidth` without the hanging offset): the
 * window as placement (placeNumberingFirstLine) sets it, less the body offset,
 * through the WORD_KASHIDA_LINE_FIT fit of that window, as the breaker's
 * available width (performAvailW) reads it. */
function numberedFirstLineTextWidth(
  operationState: PassOperationState,
  numbering: NonNullable<WrapLayoutCtx['numberingFirstLine']>,
  hangingOffset: number,
  xOffset: number,
  solverWidth: number,
): number {
  const lineMaxWidth = solverWidth + hangingOffset;
  const placed = numberedFirstLineBody(operationState, numbering, hangingOffset, xOffset, lineMaxWidth);
  if (!placed) {
    return windowLineFitWidth(operationState, { xOffset, maxWidth: lineMaxWidth },
      lineMaxWidth - operationState.paragraphFirstIndent);
  }
  const window = {
    xOffset: operationState.baseRtl ? xOffset : xOffset + hangingOffset,
    maxWidth: solverWidth,
  };
  return windowLineFitWidth(operationState, window, solverWidth - (placed.bodyIndent - placed.windowEdge));
}

/** Whether a solver window (`xOffset` from the band origin) ends at an
 * exclusion rather than at the band's line-end edge, as
 * `transaction.endsAtExclusion` records for an accepted window. */
function windowEndsAtExclusion(
  baseRtl: boolean,
  window: Readonly<{ xOffset: number; maxWidth: number }>,
  bandWidth: number,
): boolean {
  return baseRtl ? window.xOffset > 1e-9 : window.xOffset + window.maxWidth < bandWidth - 1e-9;
}

/** The horizontal band the current physical line is placed on: the
 * paragraph band, widened on a first line by its hanging indent. */
function lineBand(operationState: PassOperationState): {
  hangingOffset: number;
  lineBandX: number;
  lineBandWidth: number;
} {
  const { breakerState, maxWidth, wrapCtx, baseRtl, firstIndent } = operationState;
  const numbering = breakerState.isFirst ? wrapCtx!.numberingFirstLine : undefined;
  const hangingOffset = breakerState.isFirst
    ? (numbering?.columnOriginInsetPx === undefined
      ? Math.min(0, numbering ? numbering.authoredFirstIndentPx : firstIndent)
      : -numbering.columnOriginInsetPx) : 0;
  return {
    hangingOffset,
    lineBandX: wrapCtx!.paraX + (baseRtl ? 0 : hangingOffset),
    lineBandWidth: maxWidth - hangingOffset,
  };
}

/** Search the first admissible window for the transaction's requirement:
 * a later gap on the continuation baseline, else a new physical line. */
function placeLineWindow(
  operationState: PassOperationState,
  transaction: GapTransaction,
  rejected: GapWindow | null,
): void {
  const { breakerState, maxWidth, wrapCtx, baseRtl, firstIndent, probeFloors, preparedFloatWrap } =
    operationState;
  if (!wrapCtx) return;
  // §17.3.1.12 removes a hanging indent from the paragraph's first-line
  // indentation, not from an object's exclusion (§20.4.2.17–.19). Query the
  // expanded first-line band before subtracting floats; applying the hanging
  // offset after that subtraction would move text back inside an object.
  // Positive first-line indents remain an inset within the selected window.
  // The measured-line contract still carries the authored firstIndent: restore
  // it in the returned width so fit/tab arithmetic and planLine consume the
  // same safe window, including the mirrored logical start of RTL paragraphs.
  const numbering = breakerState.isFirst ? wrapCtx.numberingFirstLine : undefined;
  const { hangingOffset, lineBandX, lineBandWidth } = lineBand(operationState);
  const reference = {
    xLeftPt: wrapCtx.referenceXPt ?? wrapCtx.paraX,
    xRightPt: (wrapCtx.referenceXPt ?? wrapCtx.paraX) + (wrapCtx.referenceWidthPt ?? maxWidth),
    readingDirection: wrapCtx.readingDirection ?? (baseRtl ? 'rtl' : 'ltr'),
  } as const;
  // WORD_NUMBERED_FIRST_LINE_GAP_FIT: after its head unit was rejected, a
  // numbered first line admits only a window (on the expanded first-line
  // band) that holds the unit after the marker body that window resolves,
  // by break-time admission: a window that does not end at an exclusion may
  // hang the unit's trailing punctuation (§17.3.1.21).
  const numberingHead = numbering ? transaction.numberingHead : undefined;
  const numberingHangingHead = transaction.numberingHangingHead ?? numberingHead;
  const admitsWindow = numbering && numberingHead !== undefined && numberingHangingHead !== undefined
    ? (window: Readonly<{ xOffset: number; maxWidth: number }>) =>
      operationState.fitsMeasuredWidth(
        windowEndsAtExclusion(baseRtl, window, lineBandWidth) ? numberingHead : numberingHangingHead,
        numberedFirstLineTextWidth(operationState, numbering, hangingOffset, window.xOffset, window.maxWidth))
    : undefined;
  // §17.3.3.1 `w:clear` (classifyClearBreak → nextLine): the line after a
  // clearing break takes only a window whose cleared side(s) no object
  // interrupts (clearSidesFree), on this line's band, as one more condition
  // on each candidate the ordinary search below would accept, so the
  // restart shares placement's band, fit and fragment rules. The search also
  // takes the cleared band edges as events (an object boundary crossing one
  // changes the condition) and stops at the usable block end (pageH): no
  // window from there holds the line, which pagination moves on, so the
  // condition ends there.
  const clear = transaction.clear;
  const clearAdmits = clear === undefined ? undefined
    : (bandX: number, window: Readonly<{ topY: number; xOffset: number; maxWidth: number }>): boolean =>
      window.topY >= wrapCtx.pageH || clearSidesFree(
        clear, bandX + window.xOffset, bandX + window.xOffset + window.maxWidth,
        lineBandX, lineBandX + lineBandWidth,
      );
  const clearHints: LineSweepHints | undefined = clear === undefined ? undefined : {
    edgeXPts: clear === 'left' ? [lineBandX]
      : clear === 'right' ? [lineBandX + lineBandWidth] : [lineBandX, lineBandX + lineBandWidth],
    ...(Number.isFinite(wrapCtx.pageH) ? { stopYPt: wrapCtx.pageH, stopIsPageEnd: true } : {}),
    // clearAdmits holds only for windows reaching these band edges.
    ...(clear === 'right' ? {} : { reachLeftPt: lineBandX }),
    ...(clear === 'left' ? {} : { reachRightPt: lineBandX + lineBandWidth }),
  };
  // A later gap (including a same-line clear, §17.18.3) and a trailing
  // indent can only extend the line already placed on this baseline.
  const baselineOnly = (topY: number): LineSweepHints => ({ stopYPt: topY });
  // WORD_TAB_GLUED_TO_FOLLOWING_TEXT: where the stop of a leading tab lies
  // depends on the window, so each is judged for itself; the whole band holds
  // the tab in any case.
  const { tabHead } = transaction;
  const tabAdmits = tabHead && ((bandX: number, window: Readonly<{ xOffset: number; maxWidth: number }>): boolean => {
    const left = bandX + window.xOffset;
    const right = left + window.maxWidth;
    return (left <= lineBandX + 1e-9 && right >= lineBandX + lineBandWidth - 1e-9)
      || tabHead(left - wrapCtx.paraX + (breakerState.isFirst ? Math.max(0, firstIndent) : 0), right - wrapCtx.paraX);
  });
  const query = (topY: number, x: number, width: number, height: number,
    requiredWidth = transaction.requirement, givenAdmits?: LineWindowAdmission, textWindow = true,
    baselineHints?: LineSweepHints) => {
    const admits = textWindow && (clearAdmits || tabAdmits)
      ? (window: Readonly<{ topY: number; xOffset: number; maxWidth: number }>) =>
        (clearAdmits === undefined || clearAdmits(x, window))
        && (tabAdmits === undefined || tabAdmits(x, window)) && (givenAdmits === undefined || givenAdmits(window))
      : givenAdmits;
    const hints = baselineHints ?? (textWindow ? clearHints : undefined);
    // LibreOffice measures the paragraph's indents from the edge of the
    // area beside a float: the window is solved on the column band and the
    // band's indents are applied inside it.
    if (wrapCtx.indentsFromFloats === true) {
      const columnRight = wrapCtx.columnXPt + wrapCtx.columnWidthPt;
      const insetLeft = x - wrapCtx.columnXPt;
      const insetRight = columnRight - (x + width);
      if (insetLeft >= 0 && insetRight >= 0 && (insetLeft > 0 || insetRight > 0)) {
        // A column window seen from the paragraph band (the admission
        // callback judges paragraph-band windows).
        const onBand = (window: Readonly<{ topY: number; xOffset: number; maxWidth: number }>) => ({
          topY: window.topY,
          xOffset: wrapCtx.columnXPt + window.xOffset + insetLeft - x,
          maxWidth: Math.max(0, window.maxWidth - insetLeft - insetRight),
        });
        const window = solveWindow(topY, wrapCtx.columnXPt, wrapCtx.columnWidthPt, height,
          requiredWidth + insetLeft + insetRight,
          admits ? (candidate) => admits(onBand(candidate)) : undefined, hints);
        return onBand(window);
      }
    }
    return solveWindow(topY, x, width, height, requiredWidth, admits, hints);
  };
  const solveWindow = (topY: number, x: number, width: number, height: number,
    requiredWidth: number, admits: LineWindowAdmission | undefined, hints?: LineSweepHints) => {
    if (wrapCtx.lineWindow) {
      const win = wrapCtx.lineWindow({
        topYPt: topY, minimumStartWidthPt: requiredWidth,
        squareMinimumStartWidthPt: requiredWidth, probeHeightPt: height,
        paragraphXPt: x, maximumWidthPt: width,
        columnXPt: wrapCtx.columnXPt, columnWidthPt: wrapCtx.columnWidthPt,
        ...(transaction.objectHead === 'math' || clear !== undefined || wrapCtx.keepsHead ? { keepsHead: true }
          : transaction.objectHead ? { drawingHead: true } : {}),
        ...(admits ? { admitsWindow: admits } : {}),
        ...(hints ? { sweepHints: hints } : {}),
      });
      return { topY: win.topYPt, xOffset: win.xOffsetPt, maxWidth: win.maximumWidthPt };
    }
    return computePreparedLineFloatWindow(
      topY, requiredWidth, height, x, width,
      preparedFloatWrap ?? prepareFloatWrap(wrapCtx.floats),
      wrapCtx.columnXPt, wrapCtx.columnXPt + wrapCtx.columnWidthPt,
      reference, requiredWidth, admits, hints,
    );
  };
  // The requirement of a solver window: `bandX` is the absolute origin of
  // the band it was queried on (its xOffset is relative to it) and its width
  // is the solver's (the hanging offset not yet added). Every kind decision
  // goes through here so the expanded first-line band and the paragraph band
  // are never mixed.
  const bandFarEdge = baseRtl ? lineBandX : lineBandX + lineBandWidth;
  const requirementOf = (bandX: number, window: Readonly<{ xOffset: number; maxWidth: number }>): number => {
    const leftPt = bandX + window.xOffset;
    return transaction.farEdgeRequirement !== undefined
      && (baseRtl ? leftPt <= bandFarEdge + 1e-9 : leftPt + window.maxWidth >= bandFarEdge - 1e-9)
      ? transaction.farEdgeRequirement : transaction.requirement;
  };
  // WORD_KASHIDA_LINE_FIT: a window reaching the band's far edge needs
  // `farEdgeRequirement`, an interior one `requirement`. The solver is asked
  // unchanged, on the real band: first for the smaller of the two, accepting
  // its window when the window holds its own kind's requirement; else once
  // for the larger (every window that wide holds either kind: an upper bound),
  // and in between again for the smaller from the next line-grid top after
  // each refused window, as the retry steps.
  let retrySteps = KASHIDA_FLOAT_RETRY_STEP_LIMIT;
  const lineQuery = (topY: number, x: number, width: number, height: number, baselineHints?: LineSweepHints) => {
    const far = transaction.farEdgeRequirement;
    if (far === undefined || far === transaction.requirement) {
      return query(topY, x, width, height, undefined, undefined, true, baselineHints);
    }
    const low = Math.min(far, transaction.requirement);
    const high = Math.max(far, transaction.requirement);
    const holds = (window: { xOffset: number; maxWidth: number }): boolean =>
      window.maxWidth >= requirementOf(x, window);
    let window = query(topY, x, width, height, low, undefined, true, baselineHints);
    if (holds(window)) return window;
    const bound = query(topY, x, width, height, high, undefined, true, baselineHints);
    if (baselineHints) return bound;
    const pitch = lineSearchPitch(height);
    while (pitch !== null && window.topY < bound.topY && Math.abs(window.topY) <= LINE_SEARCH_Y_LIMIT_PT
      && Math.abs(topY) <= LINE_SEARCH_Y_LIMIT_PT && retrySteps > 0) {
      retrySteps -= 1;
      window = query(lineGridAfter(topY, pitch, window.topY), x, width, height, low, undefined, true, baselineHints);
      if (window.topY > bound.topY) break;
      if (holds(window)) return window;
    }
    return bound;
  };
  // `solverBandX`: the origin of the band the accepted window was queried on.
  let accepted: GapWindow & { narrowed: boolean; solverBandX: number; solverXOffset: number } | null = null;
  const cursor = transaction.cursor;
  if (cursor && !breakerState.regionExhausted) {
    const probeH = windowProbeHeight(operationState, breakerState.physicalLineIndex);
    const left = baseRtl ? lineBandX : cursor.right;
    const right = baseRtl ? cursor.left : lineBandX + lineBandWidth;
    if (probeH !== undefined && right > left) {
      // After a clearing break's same-line restart only this baseline counts
      // (§17.18.3: the text continues in the next region of the break's
      // line); without a window there the next line is placed as usual.
      const next = lineQuery(cursor.topY, left, right - left, probeH,
        baselineOnly(cursor.topY));
      if (next.topY === cursor.topY && next.maxWidth >= requirementOf(left, next)) {
        // A strictly smaller unvisited band gives monotonic horizontal
        // progress; the column and largest-side reference never shrink.
        accepted = {
          topY: next.topY,
          xOffset: left - wrapCtx.paraX + next.xOffset,
          maxWidth: next.maxWidth,
          solverWidth: next.maxWidth,
          narrowed: true,
          solverBandX: left,
          solverXOffset: next.xOffset,
        };
      }
    }
    if (!accepted) {
      // No later gap on this baseline admits the head: the physical line ends.
      transaction.cursor = null;
      openPhysicalLine(operationState);
      breakerState.currentLineTopY = transaction.requestTopY;
    }
  }
  if (!accepted) {
    const probeH = windowProbeHeight(operationState, breakerState.physicalLineIndex);
    if (probeH === undefined || breakerState.regionExhausted) {
      breakerState.lineXOffset = 0;
      breakerState.lineMaxWidth = maxWidth;
      breakerState.lineWindowLeftPt = undefined;
      breakerState.lineWindowRightPt = undefined;
      breakerState.lineMarginExtension = marginExtensionWidth(operationState);
      transaction.window = null;
      transaction.narrowed = false;
      transaction.endsAtExclusion = false;
      transaction.snapshot = null;
      return;
    }
    const win = admitsWindow
      ? query(transaction.requestTopY, lineBandX, lineBandWidth, probeH, transaction.requirement, admitsWindow)
      : lineQuery(transaction.requestTopY, lineBandX, lineBandWidth, probeH);
    // The band of this physical line, kept for its later fragments.
    breakerState.lineBandLeftPt = lineBandX;
    breakerState.lineBandRightPt = lineBandX + lineBandWidth;
    accepted = {
      topY: win.topY,
      xOffset: win.xOffset,
      maxWidth: win.maxWidth + hangingOffset,
      solverWidth: win.maxWidth,
      narrowed: win.xOffset !== 0 || win.maxWidth !== lineBandWidth,
      solverBandX: lineBandX,
      solverXOffset: win.xOffset,
    };
  }
  // After a rejection the requirement exceeds the rejected width. A window
  // still narrower than it is not admitted by the solver's exact comparison
  // (it differs only by representable rounding) or comes from a boundary
  // that does not honor the requirement. Accept it without a transaction:
  // forced placement is then the established behavior, and the search ends.
  if (rejected && accepted.narrowed
    && accepted.solverWidth < requirementOf(accepted.solverBandX,
      { xOffset: accepted.solverXOffset, maxWidth: accepted.solverWidth })) {
    accepted = { ...accepted, narrowed: false };
  }
  // A boundary that ignores the admission test (WORD_NUMBERED_FIRST_LINE_GAP_FIT,
  // a tab head) can return the rejected window again: place it forced, ending
  // the search.
  if (rejected && (admitsWindow || tabHead) && accepted.narrowed && accepted.topY === rejected.topY
    && accepted.xOffset === rejected.xOffset && accepted.solverWidth === rejected.solverWidth) {
    accepted = { ...accepted, narrowed: false };
  }
  // A window the floats left untouched (same top, whole band) does not make
  // the line float-conditioned; a later fragment of the same line does.
  // A clear's search that reached its stop line (the usable block end)
  // returns a line the region cannot hold: pagination resumes the text from
  // it in the next region, so nothing after it here queries floats again.
  if (transaction.clear && accepted.topY >= wrapCtx.pageH) breakerState.regionExhausted = true;
  if (transaction.cursor || transaction.clear || accepted.topY !== transaction.requestTopY
    || accepted.xOffset !== 0 || accepted.solverWidth !== lineBandWidth) breakerState.lineWrapAffected = true;
  breakerState.currentLineTopY = accepted.topY;
  breakerState.lineXOffset = accepted.xOffset;
  breakerState.lineMaxWidth = accepted.maxWidth;
  breakerState.lineWindowLeftPt = accepted.solverBandX + accepted.solverXOffset;
  breakerState.lineWindowRightPt = accepted.solverBandX + accepted.solverXOffset + accepted.solverWidth;
  if (numbering) placeNumberingFirstLine(operationState, numbering, hangingOffset);
  // A trailing-indent extension exists only beside an unnarrowed band, and
  // only where no exclusion intersects it on this line (§20.4.2.17–.19).
  const extension = marginExtensionWidth(operationState);
  const extensionProbeH = windowProbeHeight(operationState, breakerState.physicalLineIndex);
  if (accepted.narrowed || extension <= 0 || baseRtl || breakerState.regionExhausted) {
    breakerState.lineMarginExtension = 0;
  } else if (extensionProbeH === undefined) {
    breakerState.lineMarginExtension = extension;
  } else {
    const free = query(accepted.topY, wrapCtx.paraX + maxWidth, extension, extensionProbeH, extension,
      undefined, false, baselineOnly(accepted.topY));
    breakerState.lineMarginExtension = free.topY === accepted.topY && free.xOffset === 0
      && free.maxWidth >= extension ? extension : 0;
  }
  const { solverBandX: _solverBandX, solverXOffset: _solverXOffset, ...window } = accepted;
  transaction.window = window;
  transaction.narrowed = accepted.narrowed;
  // Absolute line-end edge versus the paragraph band edge, in reading order.
  const windowStart = wrapCtx.paraX + accepted.xOffset;
  const windowEnd = windowStart + accepted.maxWidth;
  transaction.endsAtExclusion = baseRtl
    ? windowStart > lineBandX + 1e-9
    : windowEnd < lineBandX + lineBandWidth - 1e-9;
  transaction.snapshot = null;
  if (accepted.narrowed) performCaptureGapSnapshot(operationState, true);
}

/** Record the rollback image of a narrowed fragment before its first unit.
 * Called when the window is accepted (the iterator may hold the segment being
 * processed) and again at each iterator step while the fragment is empty, so
 * content re-queued by the preceding flush (e.g. kinsoku retraction) is kept. */
export function performCaptureGapSnapshot(
  operationState: PassOperationState,
  includeInHand: boolean,
): void {
  const { breakerState } = operationState;
  const transaction = breakerState.gapTransaction;
  if (!transaction?.narrowed) return;
  const {
    lines, queue, currentLine: _line, admissions: _admissions, latinLineGaps: _gaps,
    gapTransaction: _transaction, inHand, snapBlock, ...scalars
  } = breakerState;
  transaction.snapshot = {
    scalars: { ...scalars },
    snapBlock: snapBlock ? { ...snapBlock } : null,
    linesLength: lines.length,
    queue: queue.snapshot(includeInHand ? inHand : undefined),
  };
}

/** Called by every placement path that would force its unit into the
 * current fragment. On a full band this is the established behavior; in a
 * narrowed gap the fragment is rejected (or ended before the unit). */
export function performForcedPlacement(
  operationState: PassOperationState,
  requiredWidth: number,
  unitStart = 0,
): void {
  const { breakerState } = operationState;
  const transaction = breakerState.gapTransaction;
  if (!transaction?.narrowed || !transaction.snapshot) return;
  // Inkless items before the unit (anchor characters, mark metrics) travel
  // with it; only inked content can end the fragment before the unit.
  let committed = false;
  for (let index = 0; index < unitStart && index < breakerState.currentLine.length; index += 1) {
    if (!isInklessLineItem(breakerState.currentLine[index])) {
      committed = true;
      break;
    }
  }
  const lead = committed ? breakerState.currentLine[unitStart] : undefined;
  const unit = breakerState.inHand;
  throw new LineGapRejection(requiredWidth, lead?.src ? { ...lead.src } : undefined,
    unit === undefined ? undefined : 'imagePath' in unit ? 'drawing' : 'math' in unit ? 'math' : undefined);
}

/** Lower bound of a queued unit's line-head advance, from placement's measures. */
function headUnitLowerBound(operationState: PassOperationState, segment: LayoutSeg | undefined): number {
  if (!segment) return 0;
  if ('text' in segment) return operationState.minimalLegalTextWidth(segment);
  if ('imagePath' in segment) return segment.anchor ? 0
    : (segment.lineFitWidthPt ?? segment.widthPt) * operationState.scale;
  if ('math' in segment) return operationState.measureMath(segment).width;
  return 0;
}

/** Roll a rejected fragment back and continue the search. */
export function performRejectGap(
  operationState: PassOperationState,
  rejection: LineGapRejection,
): void {
  const { breakerState, firstIndent, maxWidth } = operationState;
  const transaction = breakerState.gapTransaction;
  const snapshot = transaction?.snapshot;
  if (!transaction || !snapshot || !transaction.window) throw rejection;
  Object.assign(breakerState, snapshot.scalars);
  breakerState.snapBlock = snapshot.snapBlock
    ? { ...(snapshot.snapBlock as NonNullable<typeof breakerState.snapBlock>) }
    : null;
  breakerState.lines.length = snapshot.linesLength;
  breakerState.queue.restore(snapshot.queue);
  breakerState.currentLine = [];
  breakerState.admissions = [];
  breakerState.lineHasInk = false;
  breakerState.kinsokuBlockedLength = 0;
  breakerState.spacedKinsokuBlockedLength = 0;
  breakerState.unprotectedBlockedLength = 0;
  breakerState.latinLineGaps = [];
  breakerState.mixedSpace = createMixedSpaceState();
  breakerState.inHand = undefined;
  // A replay ends the fragment before the forced unit. If the replay cannot
  // reach that source boundary, the whole fragment is rejected instead.
  if (rejection.stopBefore && !transaction.stopBefore) {
    transaction.stopBefore = rejection.stopBefore;
    return;
  }
  transaction.stopBefore = null;
  if (rejection.object) transaction.objectHead = rejection.object;
  const rejected = transaction.window;
  if (rejection.tabHead) {
    transaction.tabHead = rejection.tabHead;
    placeLineWindow(operationState, transaction, rejected);
    return;
  }
  const numbering = breakerState.isFirst ? operationState.wrapCtx?.numberingFirstLine : undefined;
  if (numbering && transaction.cursor === null) {
    // WORD_NUMBERED_FIRST_LINE_GAP_FIT: every candidate window resolves its
    // own marker body, so the retry admits windows by the text width they
    // leave rather than by one width requirement. The unit's advance is the
    // solver's lower bound (the body never starts before the window).
    const hangingOffset = numbering.columnOriginInsetPx === undefined
      ? Math.min(0, numbering.authoredFirstIndentPx) : -numbering.columnOriginInsetPx;
    const head = Math.max(transaction.numberingHead ?? 0, rejection.requiredWidth);
    // Break-time admission may hang the head's trailing punctuation.
    const hangingHead = Math.max(transaction.numberingHangingHead ?? 0,
      hangingHeadWidth(operationState, rejection.requiredWidth));
    // A unit that the rejected window's own arithmetic admits failed for
    // another reason (non-monotone advances): take the established retry.
    if (!operationState.fitsMeasuredWidth(transaction.endsAtExclusion ? head : hangingHead,
      numberedFirstLineTextWidth(operationState, numbering, hangingOffset, rejected.xOffset, rejected.solverWidth))) {
      transaction.numberingHead = head;
      transaction.numberingHangingHead = hangingHead;
      transaction.farEdgeRequirement = undefined;
      // A window's fitted text width never exceeds fraction x its width (the
      // body offset and a reserve only reduce it), so this is a lower bound.
      // It replaces the seed requirement: that one charged the indents' body
      // offset, which each window now resolves (and admits) for itself.
      transaction.requirement = hangingHead / (operationState.lineFit?.fraction ?? 1);
      placeLineWindow(operationState, transaction, rejected);
      return;
    }
  }
  if (lineFitReduced(operationState)) {
    // WORD_KASHIDA_LINE_FIT: the established retry with the width each
    // window kind needs for its fitted width to hold the unit (the inverse of
    // lineFitWidth, offsets included as the retry below charges them).
    const hangingOffset = breakerState.isFirst ? Math.min(0, firstIndent) : 0;
    const need = lineFitWindowRequirements(operationState, rejection.requiredWidth);
    const rejectedNeed = transaction.endsAtExclusion ? need.interior : need.farEdge;
    if (rejectedNeed > rejected.solverWidth) {
      transaction.farEdgeRequirement = Math.max(transaction.farEdgeRequirement ?? transaction.requirement, need.farEdge);
      transaction.requirement = Math.max(transaction.requirement, need.interior);
    } else {
      transaction.farEdgeRequirement = undefined;
      transaction.requirement = maxWidth - hangingOffset;
    }
    placeLineWindow(operationState, transaction, rejected);
    return;
  }
  const hangingOffset = breakerState.isFirst ? Math.min(0, firstIndent) : 0;
  const required = rejection.requiredWidth
    + (breakerState.isFirst ? Math.max(0, firstIndent) : 0);
  // The forced unit did not fit this gap, so its advance exceeds the width
  // the solver admitted. A lower bound that does not (non-monotone advances)
  // sends the unit to the full band instead of creeping through gaps.
  transaction.requirement = required > rejected.solverWidth
    ? Math.max(transaction.requirement, required)
    : maxWidth - hangingOffset;
  placeLineWindow(operationState, transaction, rejected);
}

export function performAvailW(operationState: PassOperationState) {
  const { breakerState, firstIndent, widthPolicy } = operationState;
  return widthPolicy !== 'bounded'
    ? Number.POSITIVE_INFINITY
    : lineFitWidth(operationState, breakerState.lineMaxWidth - (breakerState.isFirst ? firstIndent : 0))
      + breakerState.lineStartCompressionPx + breakerState.lineTabExtension;
}

type LineFitState = Pick<PassOperationState,
  'lineFit' | 'breakerState' | 'maxWidth' | 'marginRightPx' | 'tabOriginPx' | 'baseRtl'>;

/** WORD_KASHIDA_LINE_FIT: the part of a bounded line width its text may fill.
 * The single forward helper: every admission compares with this width (via
 * availW) and {@link lineFitWindowRequirements} is its inverse per window kind. */
export function lineFitWidth(operationState: LineFitState, widthPx: number): number {
  return windowLineFitWidth(operationState, {
    xOffset: operationState.breakerState.lineXOffset, maxWidth: operationState.breakerState.lineMaxWidth,
  }, widthPx);
}

/** {@link lineFitWidth} of a given line window. */
function windowLineFitWidth(
  operationState: Pick<PassOperationState, 'lineFit' | 'maxWidth' | 'marginRightPx' | 'tabOriginPx' | 'baseRtl'>,
  window: Readonly<{ xOffset: number; maxWidth: number }>,
  widthPx: number,
): number {
  const fit = operationState.lineFit;
  if (fit === undefined) return widthPx;
  if (fit.reserveShare === 0) return widthPx * fit.fraction;
  // A reserve base cut short by a negative trailing indent never enlarges the
  // fit past the window: the reserve is at least zero.
  return widthPx * fit.fraction
    - fit.reserveShare * Math.max(0, window.maxWidth + lineReserveExtension(operationState, window));
}

/** Signed distance the reserve base runs past a line window's far edge: from
 * the window's far edge to the container edge past the trailing indent when
 * the window reaches the band's far edge (no float narrows that side), else
 * zero (paraX-relative px; RTL mirrored). Negative for a negative indent. */
function lineReserveExtension(
  operationState: Pick<PassOperationState, 'maxWidth' | 'marginRightPx' | 'tabOriginPx' | 'baseRtl'>,
  window: Readonly<{ xOffset: number; maxWidth: number }>,
): number {
  const { maxWidth, marginRightPx, tabOriginPx, baseRtl } = operationState;
  if (baseRtl) return window.xOffset > 1e-9 ? 0 : tabOriginPx + window.xOffset;
  const end = window.xOffset + window.maxWidth;
  return end < maxWidth - 1e-9 ? 0 : marginRightPx - end;
}

/** The solver width each window kind needs for its {@link lineFitWidth} to
 * hold `advancePx`: the smallest width of the monotone fitted width, for an
 * interior window (no extension) and for one reaching the band's far edge
 * (the signed trailing-indent extension), the hanging offset placement adds
 * and the first-line indent admission subtracts included. */
function lineFitWindowRequirements(
  operationState: Pick<PassOperationState, 'lineFit' | 'breakerState' | 'wrapCtx' | 'firstIndent'
    | 'maxWidth' | 'marginRightPx' | 'tabOriginPx' | 'baseRtl'>,
  advancePx: number,
): { interior: number; farEdge: number } {
  const fit = operationState.lineFit!;
  const { breakerState, firstIndent, maxWidth, marginRightPx, tabOriginPx, baseRtl } = operationState;
  const indent = breakerState.isFirst ? firstIndent : 0;
  // The hanging offset the retry charges (placement re-anchors a numbered
  // first line at its resolved body, so its authored hanging is not added).
  const hanging = breakerState.isFirst ? Math.min(0, firstIndent) : 0;
  // lineMaxWidth L = solver width + hanging; fit = (L - indent) * f - s * max(0, L + e).
  const lineWidthFor = (extension: number): number => {
    const unreserved = advancePx / fit.fraction + indent;
    if (fit.reserveShare === 0 || unreserved + extension <= 0) return unreserved;
    return (advancePx + fit.fraction * indent + fit.reserveShare * extension) / (fit.fraction - fit.reserveShare);
  };
  const farExtension = baseRtl ? tabOriginPx : marginRightPx - maxWidth;
  return { interior: lineWidthFor(0) - hanging, farEdge: lineWidthFor(farExtension) - hanging };
}

/** Whether WORD_KASHIDA_LINE_FIT narrows this paragraph's fit width. */
export function lineFitReduced(operationState: Pick<PassOperationState, 'lineFit'>): boolean {
  const fit = operationState.lineFit;
  return fit !== undefined && (fit.fraction !== 1 || fit.reserveShare !== 0);
}

export function performFitsMeasuredWidth(
  operationState: PassOperationState,
  used: number,
  available: number,
): boolean {
  const { breakerState, firstIndent, widthPolicy } = operationState;

  // Intrinsic AutoFit widths can become the exact final line width. The
  // margin subtraction and point/pixel round trip may differ by an ulp from
  // the same shaped advance. Use the shared line-fit numerical epsilon, not an
  // Office width allowance, before forcing an emergency split.
  if (fitsLineWidth(used, available)) return true;
  if (
    widthPolicy !== 'bounded' ||
    !Number.isFinite(used) ||
    !Number.isFinite(breakerState.lineMaxWidth)
  ) {
    return false;
  }
  // The reversed operation order applies only to the full width; a reduced
  // fit width (WORD_KASHIDA_LINE_FIT) is compared as computed by availW.
  const fit = operationState.lineFit;
  if (fit !== undefined && (fit.fraction !== 1 || fit.reserveShare !== 0)) return false;
  return used + (breakerState.isFirst ? firstIndent : 0) <= breakerState.lineMaxWidth;
}

/** A segment of a list label emitted as leading runs (`LayoutSegSource.listLabel`). */
export function isListLabelItem(segment: LayoutTextSeg | LayoutImageSeg | LayoutMathSeg | LayoutTabSeg): boolean {
  return 'listLabel' in segment && segment.listLabel !== undefined;
}

/** A letter or digit of a word: any Unicode letter or number outside the
 * scripts that break between characters (CJK). South-East Asian letters
 * count too, conservatively: a cut at one of their dictionary breaks only
 * costs the paragraph a second layout with the established rules. */
const WORD_LETTER_RE = /[\p{L}\p{N}]/u;
const NON_WORD_SCRIPT_RE =
  /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}\p{Script=Bopomofo}\p{Script=Yi}]/u;

function wordLetter(character: string | undefined): boolean {
  return character !== undefined && !isCjkBreakChar(character.codePointAt(0)!)
    && WORD_LETTER_RE.test(character) && !NON_WORD_SCRIPT_RE.test(character);
}

/** A character that extends the grapheme cluster before it (UAX #29
 * Extend, ZWJ, SpacingMark: marks, joiners, variation selectors, tags). */
const CLUSTER_EXTEND_RE = /^[\p{M}\u200C\u200D\uFE00-\uFE0F\u{E0020}-\u{E007F}\u{E0100}-\u{E01EF}]$/u;

/** WORD_KINSOKU_TABLES library policy: whether the line about to close,
 * laid out under the per-language tables, is one the established rules
 * would not produce by themselves:
 * - its ink (trailing U+0020 spaces excluded) runs past the width its
 *   admissions used (the band, with any accepted interword compression) by
 *   more than one final mark the paragraph's hanging policy lets hang
 *   (§17.3.1.21 overflowPunct, WORD_JUSTIFICATION_PUNCTUATION_HANG: none
 *   where that policy hangs no mark), or
 * - it ends inside a run of Latin letters or digits with no break
 *   opportunity at its end ({@link kinsokuTablesCutWord}).
 * The check is conservative: a line the established rules would produce as
 * well only costs the paragraph a second layout with those rules
 * (paragraph-measure.ts). Bounded passes under the tables only. */
function kinsokuTablesUnsafe(operationState: PassOperationState): boolean {
  if (operationState.widthPolicy !== 'bounded' || operationState.kinsoku.spacedLineStartForbidden === undefined) return false;
  const end = overflowingLineEnd(operationState, / +$/u);
  // Only a mark the paragraph lets hang past the band counts, in a paragraph
  // with overflowPunct on: a forbidden leader kept on the line past it is a
  // placement the established rules decide (and keep, where their table
  // names it too).
  return end !== undefined && !fitsLineWidth(end.overflowPx, end.hangingMarkPx);
}

/** The end of the line about to close when its ink, without the trailing
 * spaces `spaces` matches, runs past the width its admissions used (the band,
 * with any accepted interword compression): by how much, and the advance of
 * its final mark where the paragraph's policy lets that mark hang (0
 * otherwise). undefined for a line that fits. */
function overflowingLineEnd(
  operationState: PassOperationState, spaces: RegExp,
): Readonly<{ overflowPx: number; hangingMarkPx: number }> | undefined {
  const { breakerState, strAdvance } = operationState;
  const allowance = operationState.availW() + breakerState.justifiedCompressionPx;
  // The closed width bounds the ink: a line that fits with its trailing
  // spaces needs no measuring.
  if (fitsLineWidth(breakerState.currentWidth, allowance)) return undefined;
  const line = breakerState.currentLine;
  let ink = breakerState.currentWidth;
  let lastInk: LayoutTextSeg | undefined;
  let lastInkText = '';
  for (let index = line.length - 1; index >= 0; index -= 1) {
    const item = line[index]!;
    if (!('text' in item)) break;
    const trimmed = item.text.replace(spaces, '');
    if (trimmed.length < item.text.length) {
      ink -= strAdvance(item, item.text) - (trimmed.length > 0 ? strAdvance(item, trimmed) : 0);
    }
    if (trimmed.length > 0) { lastInk = item; lastInkText = trimmed; break; }
  }
  if (fitsLineWidth(ink, allowance)) return undefined;
  const end = { overflowPx: ink - allowance, hangingMarkPx: 0 };
  // A paragraph whose hanging policy hangs no mark grants none.
  if (!operationState.overflowPunct || lastInk === undefined || operationState.cjkClosingMarkHang === 'none') return end;
  const mark = String.fromCodePoint(lastInkText.codePointAt(lastInkText.length - (
    lastInkText.length > 1 && /[\uDC00-\uDFFF]$/.test(lastInkText) ? 2 : 1))!);
  const head = lastInkText.slice(0, lastInkText.length - mark.length);
  // Where the line ended is decided: the character after the mark has no say.
  if (!markMayHang(operationState, lastInk, mark, () => head.length, lastCharacterOf(head), () => undefined)) return end;
  // Prefix advances only: the mark's share of its segment's advance.
  end.hangingMarkPx = strAdvance(lastInk, lastInkText) - (head.length > 0 ? strAdvance(lastInk, head) : 0);
  return end;
}

/** The base character of the grapheme cluster a line ends with, read back
 * over extending characters across text segments; undefined where an item
 * that is not text ends the line. */
function lineEndBase(line: readonly LayoutSeg[]): string | undefined {
  for (let index = line.length - 1; index >= 0; index -= 1) {
    const item = line[index]!;
    if (!('text' in item)) return undefined;
    const characters = [...item.text];
    for (let at = characters.length - 1; at >= 0; at -= 1) {
      if (!CLUSTER_EXTEND_RE.test(characters[at]!)) return characters[at];
    }
  }
  return undefined;
}

/** The character a line begins with (list labels skipped), when text. */
function lineStartCharacter(line: readonly LayoutSeg[]): string | undefined {
  for (const item of line) {
    if (isListLabelItem(item as LayoutTextSeg)) continue;
    if (!('text' in item)) return undefined;
    if (item.text.length > 0) return String.fromCodePoint(item.text.codePointAt(0)!);
  }
  return undefined;
}

/** Whether the boundary between two lines cuts a word of
 * WORD_KOREAN_WORD_BREAKS, which no kinsoku table governs. */
function cutsKoreanWord(line: readonly LayoutSeg[], next: readonly LayoutSeg[]): boolean {
  const before = line.at(-1);
  const after = next.find((item) => !isListLabelItem(item as LayoutTextSeg));
  return before !== undefined && 'text' in before && after !== undefined && 'text' in after
    && (before.wholeWord === true || after.wholeWord === true) && !before.text.endsWith(' ');
}

/** WORD_KINSOKU_TABLES library policy, the second half of
 * {@link kinsokuTablesUnsafe}: the line before the one about to close ends
 * inside a run of Latin letters or digits that this line goes on with (no
 * break opportunity lies between two such letters). Read when the next line
 * closes, as a retraction queues its tail only after the line ends.
 *
 * Every such end counts, also the emergency split of a word wider than its
 * line, which the established rules make as well: whether they would cut
 * that word there depends on where their own lines start (a ruby cell or a
 * mark the tables move down shifts every later start), so only their own
 * layout says. No cut is exempted by evidence local to the line; the pass
 * stops at the first one (KinsokuTablesUnsafeStop), which bounds the cost
 * of the second layout by the lines before it. */
function kinsokuTablesCutWord(operationState: PassOperationState): boolean {
  const { breakerState, kinsoku } = operationState;
  if (operationState.widthPolicy !== 'bounded' || kinsoku.spacedLineStartForbidden === undefined) return false;
  const previous = breakerState.lines.at(-1);
  if (previous === undefined || previous.endsWithBreak || previous.kinsokuTablesUnsafe) return false;
  // The base of the cluster the line ends with, and the line's lead: a
  // mark extending that cluster continues the word too.
  const start = lineStartCharacter(breakerState.currentLine);
  return wordLetter(lineEndBase(previous.segments))
    && (wordLetter(start) || (start !== undefined && CLUSTER_EXTEND_RE.test(start)));
}

/** WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND, WORD_LINE_END_PUNCTUATION_OVERHANG:
 * move the overflow of a closed line into its marks. A compressible mark at
 * its end hangs whole only where all of them together cannot take it; without
 * such a mark the line gives what was admitted, a retraction may have left
 * less. */
function settleLineMarks(operationState: PassOperationState): void {
  const { breakerState, scale, characterGrid } = operationState;
  const { currentLine, punctuationCompressionPx: admittedPx, punctuationOverhangs } = breakerState;
  const mayHang = lineEndMarkMayHang(operationState);
  if (!(breakerState.currentWidth > operationState.availW()) || !(admittedPx > 0 || mayHang)) return;
  const { spacePx, mark } = onDemandLineEnd(currentLine, operationState.strAdvance);
  const overflow = breakerState.currentWidth - spacePx - operationState.availW();
  const hangable = mayHang && mark?.compressible === true;
  if (!(overflow > 0) || !(admittedPx > 0 || hangable)) return;
  const facts = onDemandLineFacts(currentLine, scale, characterGrid);
  const hanging = hangable && overflow > facts.capacity - (punctuationOverhangs ? facts.gaps / 2 : 0) + 1e-6 ? mark : undefined;
  const takenPx = hanging ? overflow + spacePx - hanging.advancePx() : hangable ? overflow : Math.min(admittedPx, overflow);
  breakerState.currentWidth -= materializeOnDemandCompression(currentLine, takenPx, scale, characterGrid,
    hanging, punctuationOverhangs, 0, !mayHang).removedPx;
}

/** WORD_MODE15_JUSTIFIED_SHARES: move the overflow of a closed line into its
 * marks and gaps; what its U+0020 give becomes the line's accepted
 * compression. Returns false for a line of another rule. */
function settleJustifiedShares(operationState: PassOperationState): boolean {
  const { breakerState, scale, characterGrid, availW } = operationState;
  const { currentLine } = breakerState;
  if (!(breakerState.currentWidth > availW()) || !justifiedSharesApply(operationState)
    || !holdsEastAsianText(currentLine)) return false;
  const model = lineGapModel(currentLine.map((item) => gapSegment(operationState, item)), undefined, false);
  const { capacity, gaps } = onDemandLineFacts(currentLine, scale, characterGrid);
  const spaces = model.S - gaps;
  // The band of a margin-allocated tab cell ends at the margin.
  const overflow = model.visibleWidthPx - availW()
    - (currentLine.some(isMarginAllocatedTab) ? breakerState.lineMarginExtension : 0);
  const admittedPx = Math.max(breakerState.justifiedCompressionPx, breakerState.punctuationCompressionPx);
  breakerState.justifiedCompressionPx = 0;
  if (!(overflow > 0)) return true;
  const { spacePx, mark } = onDemandLineEnd(currentLine, operationState.strAdvance);
  const hangable = mark !== undefined && markMayHang(operationState, mark.segment,
    String.fromCodePoint(mark.segment.text.codePointAt(mark.end)!), () => mark.end, lastCharacterOf(mark.segment.text.slice(0, mark.end)), () => undefined);
  const hanging = hangable && overflow > wordJustifiedLineShrink({ spaces, marks: capacity - gaps, gaps }) + 1e-6 ? mark : undefined;
  const taken = hanging ? overflow + spacePx - hanging.advancePx() : hangable ? overflow : Math.min(admittedPx, overflow);
  const { removedPx, spacesPx } = materializeOnDemandCompression(currentLine, taken, scale, characterGrid,
    hanging, true, wordJustifiedLineShrink({ spaces, marks: 0, gaps: 0 }), !hangable);
  breakerState.currentWidth -= removedPx;
  breakerState.justifiedCompressionPx = spacesPx;
  return true;
}

/** WORD_KINSOKU_TABLES library policy, the third part of
 * {@link kinsokuTablesUnsafe}: the line before the one about to close ends
 * at a boundary the tables forbid, read off the two lines as they closed by
 * the rule every search for a boundary decides by (kinsoku.ts
 * lineEndForbidden): the character ending the line (the base of its last
 * grapheme cluster) may not end one or the character leading this line may
 * not begin one, across the U+0020 spaces that end the line by the
 * across-space sets. A placement no legal boundary was left for commits
 * such an end (an emergency split of a unit wider than its line, which
 * reads widths only; a head forced onto an empty line), and the unit may be
 * wider than the line only by the tables' own glue or the items they moved
 * down. Whatever path made the end, the paragraph is laid out with the
 * established rules instead, so one the tables keep never breaks them. */
function kinsokuTablesForbiddenEnd(operationState: PassOperationState): boolean {
  const { breakerState, kinsoku, lineEdgeRules } = operationState;
  if (operationState.widthPolicy !== 'bounded' || kinsoku.spacedLineStartForbidden === undefined
    || !lineEdgeRules.enabled) return false;
  const previous = breakerState.lines.at(-1);
  if (previous === undefined || previous.endsWithBreak || previous.kinsokuTablesUnsafe) return false;
  const lead = lineStartCharacter(breakerState.currentLine);
  return lead !== undefined && !cutsKoreanWord(previous.segments, breakerState.currentLine)
    && lineEndForbidden(previous.segments, lead.codePointAt(0)!, lineEdgeRules,
      spacedKinsokuEdges(lineEdgeRules, topLineAllowanceAvailable(operationState.wrapCtx)));
}

export function performFlush(
  operationState: PassOperationState,
  forceHeight?: number,
  brTerminated = false,
  nextStart?: LineBoundary,
) {
  const {
    breakerState,
    materializeLatinSpaceCompression,
    lineHeadRequirement,
    startLine,
    bidiCustomStopsPx,
    bidiIntervalPx,
    endBoundary,
    strAdvance,
    decimalAlignmentPoint,
    firstIndent,
    scale,
    wrapCtx,
    tabOriginPx,
    marginRightPx,
    baseRtl,
  } = operationState;

  // An anchor character or paragraph-mark metric has no advance; it moves
  // with the unit that follows it. A narrowed fragment holding only such
  // items cannot end before that unit: the unit is its head (forced here).
  // Tabs and breaks are pen/line controls, not such units.
  const followingUnit = headUnitLowerBound(operationState, breakerState.inHand);
  if (!brTerminated && nextStart !== undefined && followingUnit > 0
    && breakerState.currentLine.length > 0 && breakerState.currentLine.every(isInklessLineItem)) {
    operationState.forcedPlacement(followingUnit);
  }
  materializeLatinSpaceCompression();
  const settledShares = settleJustifiedShares(operationState);
  if (!settledShares && !performSettleMixedSpaces(operationState)) settleLineMarks(operationState);
  // Only widths are read of an intrinsic pass, not the box of its lines.
  const sizesLines = operationState.widthPolicy !== 'intrinsic';
  const emBoxMetrics = sizesLines ? sizeTabOnlyLine(operationState) : undefined;
  // WORD_TRAILING_BREAK_LINE_HEIGHT: a line that holds only its break.
  if (sizesLines && breakerState.breakCharacter && breakerState.currentLine.length === 0 && breakerState.lineHeight === 0) {
    const character = breakerState.breakCharacter();
    const box = performTextSegmentBox(operationState, character);
    addLineMetrics(operationState, character, box.height, box.ascent, box.descent);
  }
  settleClosedPairs(breakerState.currentLine, scale);
  // The line's content and widths are decided. A segment holding several
  // applied §17.3.2.20 languages (a language seam is never a segment
  // boundary while lines are broken) becomes one segment per language here,
  // before the visual order and the retained gap plan are taken, and so does
  // one that holds several bidi levels. A paragraph without such a segment
  // (always, without languages and right-to-left text) skips this.
  if (operationState.widthPolicy !== 'intrinsic') {
    const advance = (stretch: LayoutTextSeg) => operationState.strNaturalAdvance(stretch, stretch.text);
    const slice = (segment: LayoutTextSeg, start: number, end: number): LayoutTextSeg => ({
      ...segment,
      ...RESET_SLICED_TEXT_MEASUREMENT,
      text: segment.text.slice(start, end),
      ...slicedTextMetadata(segment, start, end),
      seaBreaks: stretchSeaBreaks(segment.seaBreaks, start, end),
      ...(start > 0 && segment.src ? { src: advanceLineBoundary(segment.src, start) } : {}),
    });
    if (breakerState.languageRanges) {
      breakerState.currentLine = splitLineLanguageParts(breakerState.currentLine, advance, slice, uax14SeamJoins);
    }
    const levels = lineLevelParts(breakerState.currentLine, baseRtl, tabLineOrderModel(operationState.bidiOrdering),
      brTerminated || (nextStart === undefined && breakerState.queue.peek() === undefined) ? undefined
        : { beforeMode15: operationState.bidiOrdering?.lineEndJustificationBeforeMode15 !== false });
    if (levels) {
      breakerState.currentLine = splitLineParts(
        breakerState.currentLine, (segment) => levels.get(segment), advance, slice, uax14SeamJoins);
    }
  }
  breakerState.currentWidth += applyBidiTabPostPass({
    baseRtl,
    bidiOrdering: operationState.bidiOrdering,
    decimalOrder: operationState.passContext.decimalOrder,
    ...(operationState.lineFit ? { fitWidth: operationState.availW() } : {}),
    currentLine: breakerState.currentLine,
    marginRightPx,
    maxWidth: operationState.maxWidth,
    lineXOffset: breakerState.lineXOffset,
    lineMaxWidth: breakerState.lineMaxWidth,
    isFirst: breakerState.isFirst,
    firstIndent,
    tabOriginPx,
    bidiCustomStopsPx,
    bidiIntervalPx,
    decimalAlignmentPoint,
    strAdvance,
  });
  // A vertical line whose every item shares one w:position stays on its axis,
  // and the first line's numbering marker shares the position of such a line.
  // Images and math provide a zero-position reference; tabs and spaces do not
  // contribute vertical metrics. The fixed drop-cap path keeps its paint-only
  // lowering and therefore opts out.
  let verticalPositioned = false;
  for (const segment of breakerState.currentLine) {
    if (sharesNoPosition(segment)) continue;
    const position = 'text' in segment && segment.positionExtendsLineBox !== false
      ? (segment.position ?? 0) : 0;
    if (breakerState.positionReferencePt === undefined) breakerState.positionReferencePt = position;
    else if (breakerState.positionReferencePt !== position) breakerState.positionReferencePt = null;
    if (position !== 0 && 'text' in segment && (segment.verticalRun === true || segment.tateChuYoko === true
      || segment.verticalFrameRun === 'upright')) verticalPositioned = true;
  }
  const linePositionReferencePt = breakerState.positionReferencePt ?? 0;
  // §17.3.3.1 — the break is one run among the line's runs: its own size
  // participates in the line height but must not override a taller peer.
  const contentHeight =
    forceHeight !== undefined
      ? Math.max(breakerState.lineHeight, forceHeight)
      : breakerState.lineHeight || 10;
  // If the line has no measured content (empty/line-break line), synthesize
  // stable ascent/descent from the effective font size so wrap/baseline math
  // stays consistent with non-empty lines.
  const hasContent = breakerState.lineAscent > 0 || breakerState.lineDescent > 0;
  // WORD_VERTICAL_LINE_CENTRED_BOX: a vertical line whose every item shares
  // one position keeps its glyphs on the unmoved axis; a raise larger than
  // the tail half extends the tail by the excess, a lowering adds nothing.
  const verticalUniformPx = linePositionReferencePt !== 0 && verticalPositioned
    ? linePositionReferencePt * scale : 0;
  // Both sides are restored from their signed values: a raise or lowering
  // larger than a half box takes that side below zero before it is undone.
  const unmovedDescent = breakerState.lineSignedDescent + verticalUniformPx;
  // WORD_POSITIONED_RUN_LINE_BOX: what the positions of a horizontal line's
  // items add to the box the same items make unmoved.
  const unmovedSinglePx = breakerState.lineUnmovedAscent + breakerState.lineUnmovedDescent;
  const lineExtraPx = verticalPositioned || !hasContent ? 0
    : Math.max(0, breakerState.lineAscent + breakerState.lineDescent - unmovedSinglePx);
  // WORD_EQUATION_LINE_BOX: an equation adds to the line, not to its text.
  const positionExtraPx = breakerState.lineHasEquation ? 0 : lineExtraPx;
  const contentAscent = hasContent
    ? (verticalUniformPx === 0 ? breakerState.lineAscent
      : Math.max(0, breakerState.lineSignedAscent - verticalUniformPx))
    : contentHeight * scale * 0.8;
  const desc = hasContent
    ? (verticalUniformPx === 0 ? breakerState.lineDescent
      : Math.max(0, unmovedDescent, verticalUniformPx))
    : contentHeight * scale * 0.2;
  // A picture-bullet marker metric joins that box (its own or synthesized)
  // as a minimum ascent above the baseline.
  const actualAscent = Math.max(contentAscent, breakerState.lineMarkerAscent);
  // The drawing run is a minimum, not a hidden glyph: only real text
  // contributes descent. VML's separately owned minimum changes advance only.
  const objectExtra = Math.max(0, breakerState.lineObjectBaselineMinimum - actualAscent - desc);
  const asc = actualAscent + objectExtra;
  const textIntendedSingle = breakerState.lineIntendedSingle > 0
    ? breakerState.lineIntendedSingle + positionExtraPx : 0;
  const physicalIntendedSingle = Math.max(textIntendedSingle, breakerState.lineObjectAdvanceMinimum);
  const h = Math.max(contentHeight, breakerState.lineMarkerHeight);
  const visibleAscent = breakerState.lineHasVisibleMetrics && verticalUniformPx === 0
    ? Math.max(breakerState.lineVisibleAscent, breakerState.lineMarkerAscent) + objectExtra
    : asc;
  const visibleDescent = breakerState.lineHasVisibleMetrics && verticalUniformPx === 0
    ? breakerState.lineVisibleDescent
    : desc;
  // Keep this explicit even for box-only VML: its larger physical intended
  // single reserves below-space, not a centred visible baseline box.
  const visibleIntendedSingle = breakerState.lineHasVisibleMetrics
    ? breakerState.lineVisibleIntendedSingle + (breakerState.lineVisibleIntendedSingle > 0 ? positionExtraPx : 0)
    : textIntendedSingle;
  const gridCountSingle = Math.max(
    (breakerState.lineGridCountSingle && breakerState.lineGridCountSingle + positionExtraPx) ||
      (breakerState.lineEastAsian
        ? eastAsianGridCountSinglePx(breakerState.lineIntendedSingle, contentHeight * scale)
        : contentAscent + desc),
    breakerState.lineMarkerAscent,
  );
  // A picture-bullet marker metric takes its line's own text leading: the
  // natural single line of the content (or of a break's synthesized box),
  // never the paragraph mark's. An inline picture keeps its established union
  // with the paragraph mark.
  const inlinePictureTextSingle = breakerState.lineHasInlinePicture
    ? Math.max(breakerState.lineIntendedSingle, breakerState.linePictureMarkSingle)
    : breakerState.lineMarkerAscent > 0
      ? Math.max(breakerState.lineIntendedSingle, contentAscent + desc)
      : 0;
  const latinGridCountSingle = breakerState.lineLatinGridCountSingle > 0
    ? breakerState.lineLatinGridCountSingle + positionExtraPx : 0;
  // WORD_VERTICAL_LINE_CENTRED_BOX: the extent a w:position adds to a vertical
  // line is not multiplied by an automatic multiple; the multiple applies to
  // the single line.
  const verticalSinglePx = breakerState.lineIntendedSingle;
  const verticalPositionAuto = verticalPositioned && verticalSinglePx > 0
    && asc + desc > verticalSinglePx
    ? { normalSinglePx: verticalSinglePx, extraPx: asc + desc - verticalSinglePx }
    : undefined;
  const normalSinglePx = Math.max(unmovedSinglePx, breakerState.lineIntendedSingle);
  const positionAuto = verticalPositionAuto ?? (lineExtraPx > 0
    ? {
      normalSinglePx,
      extraPx: breakerState.lineHasEquation ? Math.max(0, asc + desc - normalSinglePx) : lineExtraPx,
    }
    : undefined);
  // Admission-only C0 lines have no retained gap-plan consumer. Accepted
  // contraction still rebuilds from the actual closing members (including
  // forced followers/retraction) before the existing overflow clamp.
  const contracts = justifiedCompressionApplies(operationState);
  let compressionPx = breakerState.justifiedCompressionPx;
  let justifiedGapPlan = contracts && (!operationState.justifiedCompressionAdmissionOnly || compressionPx > 0)
    // (The automatic gaps of a WORD_MODE15_JUSTIFIED_SHARES line are settled.)
    ? lineGapModel(breakerState.currentLine.map(s => settledShares && compressionPx > 0
      ? { ...gapSegment(operationState, s), leadingGapPx: undefined } : gapSegment(operationState, s)))
    : undefined;
  const lineEnd = operationState.isJustified ? overflowingLineEnd(operationState, /[ \u3000]+$/u) : undefined;
  let hangingMarkPx = lineEnd && fitsLineWidth(lineEnd.overflowPx, lineEnd.hangingMarkPx) ? lineEnd.hangingMarkPx : 0;
  if (hangingMarkPx > 0 && !settledShares && operationState.justifiedCompression === true && !operationState.baseRtl) {
    // WORD_JUSTIFIED_HANGING_MARK_OUTSIDE_BAND: in mode 15 the mark stays
    // inside where the line's spaces can take the whole overflow.
    const model = justifiedGapPlan ?? lineGapModel(breakerState.currentLine.map(s => gapSegment(operationState, s)));
    const overflowPx = model.visibleWidthPx - operationState.availW();
    if (!wordJustifiedCompressionExceedsCap(overflowPx, model.S)) {
      hangingMarkPx = 0;
      if (contracts) {
        justifiedGapPlan = model;
        compressionPx = overflowPx;
      }
    }
  }
  // A line of list-label segments only leaves the first-line indent to the
  // next line: label lines keep it through the body's first line.
  const listLabelOnly = breakerState.currentLine.length > 0
    && breakerState.currentLine.every(isListLabelItem);
  const unsafe = kinsokuTablesUnsafe(operationState);
  const cutWord = kinsokuTablesCutWord(operationState) || kinsokuTablesForbiddenEnd(operationState);
  if ((unsafe || cutWord) && operationState.kinsokuTablesStop === true) throw KINSOKU_TABLES_UNSAFE_STOP;
  if (cutWord) breakerState.lines.at(-1)!.kinsokuTablesUnsafe = true;
  breakerState.lines.push({
    ...(unsafe ? { kinsokuTablesUnsafe: true as const } : {}),
    ...(breakerState.isFirst && breakerState.numberingFirstLine
      ? { numberingFirstLine: breakerState.numberingFirstLine } : {}),
    ...(breakerState.isFirst && breakerState.lines.length > 0
      ? { listLabelFirstIndent: true as const } : {}),
    ...(breakerState.lineLabelShiftPx !== 0
      ? { listLabelShiftPx: breakerState.lineLabelShiftPx } : {}),
    // WORD_TOP_LINE_PUNCTUATION_COMPRESSION: drawn as decided when the line's
    // measure was chosen (decideLineStartCompression); a line that took no
    // ink took no mark.
    ...(breakerState.lineStartCompressionPx > 0 && breakerState.lineHasInk
      ? { lineStartCompressionPx: breakerState.lineStartCompressionPx } : {}),
    physicalLineIndex: breakerState.physicalLineIndex,
    ...(justifiedGapPlan
      ? {
          // A unit forced onto a compressed line afterwards (a kinsoku
          // leader or glued follower) lengthens it; the retained overflow is
          // that of the line actually closed, which paint distributes.
          // The accepted compression, never more than the closed line's own
          // overflow (a retraction may shorten it). A unit forced onto the
          // line afterwards (a kinsoku leader or glued follower) overflows
          // beyond it instead of shrinking gaps past the accepted amount.
          justifiedCompressionPx: Math.min(
            compressionPx,
            Math.max(0, justifiedGapPlan.visibleWidthPx - operationState.availW()),
          ),
          gapPlan: justifiedGapPlan,
        } : {}),
    ...(hangingMarkPx > 0 ? { hangingMarkPx } : {}),
    segments: breakerState.currentLine,
    height: h,
    ascent: asc,
    descent: desc,
    visibleAscent,
    visibleDescent,
    visibleIntendedSingle,
    intendedSingle: physicalIntendedSingle,
    latinGridCountSingle,
    ...(inlinePictureTextSingle > 0 ? { inlinePictureTextSingle } : {}),
    positionAuto,
    ...(linePositionReferencePt !== 0 ? { sharedPosition: true as const } : {}),
    // Empty/synthetic East Asian lines use the same design-height rule as a
    // text run; their synthesized Canvas box must not reintroduce a
    // scale-dependent cell count.
    gridCountSingle,
    xOffset: breakerState.lineXOffset,
    availWidth: breakerState.lineMaxWidth,
    // WORD_TAB_STOP_PAST_LINE_END: a line that a stop took past its end is as
    // wide as its text, so no alignment or justification moves it.
    ...(breakerState.lineTabExtension > 0
      ? { marginExtension: Math.max(0, breakerState.currentWidth + (breakerState.isFirst ? firstIndent : 0)
        - trailingSpaceSuffixWidth(breakerState.currentLine, operationState) - breakerState.lineMaxWidth) }
      : breakerState.currentLine.some(isMarginAllocatedTab)
        ? { marginExtension: breakerState.lineMarginExtension } : {}),
    topY: wrapCtx ? breakerState.currentLineTopY : undefined,
    ...(breakerState.lineWrapAffected ? { wrapAffected: true as const } : {}),
    hasRuby: breakerState.lineHasRuby,
    eastAsian: breakerState.lineEastAsian,
    endsWithBreak: brTerminated,
    consumedEnd: nextStart ?? breakerState.queue.peek()?.src
      ?? (brTerminated ? { ...endBoundary, trailingEmptyLine: true } : endBoundary),
  });
  if (wrapCtx) {
    if (!brTerminated && nextStart !== undefined) {
      breakerState.fragmentCursor = {
        topY: breakerState.currentLineTopY,
        left: wrapCtx.paraX + breakerState.lineXOffset
          + (breakerState.isFirst ? Math.min(0, firstIndent) : 0),
        right: wrapCtx.paraX + breakerState.lineXOffset + breakerState.lineMaxWidth,
      };
    }
    // Use the physical allocation that supplied the exclusion probe. Local
    // fragment metrics can be smaller than a later gap or paragraph-wide ruby
    // reserve (§17.3.3.25); they cannot independently advance the next origin.
    breakerState.currentLineTopY += operationState.probeHeights?.[breakerState.physicalLineIndex]
      ?? wrapCtx.lineBoxH(
      asc,
      desc,
      breakerState.lineHasRuby,
      physicalIntendedSingle,
      breakerState.lineEastAsian,
      gridCountSingle,
      positionAuto,
      inlinePictureTextSingle,
      latinGridCountSingle,
    );
    if (brTerminated && breakerState.breakClear) applyClearBreak(operationState, breakerState.breakClear);
  }
  breakerState.currentLine = [];
  breakerState.admissions = [];
  breakerState.lineHasInk = false;
  breakerState.kinsokuBlockedLength = 0;
  breakerState.spacedKinsokuBlockedLength = 0;
  breakerState.unprotectedBlockedLength = 0;
  breakerState.currentWidth = 0;
  breakerState.justifiedGapModel = undefined;
  breakerState.justifiedCompressionPx = 0;
  breakerState.punctuationCompressionPx = 0;
  breakerState.justifiedUnitEnd = undefined;
  breakerState.latinLineEligible = true;
  breakerState.latinLineGaps = [];
  breakerState.latinFirstGap = 0;
  breakerState.latinLineRoomPx = 0;
  breakerState.lineLabelShiftPx = 0;
  breakerState.isFirst = breakerState.isFirst && listLabelOnly;
  if (emBoxMetrics) Object.assign(breakerState, emBoxMetrics);
  startLine(lineHeadRequirement(nextStart));
}

/** ECMA-376 §17.3.3.1 `w:clear`: once the line a clearing text-wrapping
 * break ends is closed, decide on that line what the break does
 * (`classifyClearBreak` holds the rule): continue in the next text region
 * of the same line, or have the next line's window search require its
 * cleared side(s) to be free. Like line windows, it needs
 * the observed probe bands: the first, unconstrained pass leaves it out. */
function applyClearBreak(operationState: PassOperationState, clear: BreakClear): void {
  const { breakerState, wrapCtx, maxWidth, baseRtl, preparedFloatWrap } = operationState;
  if (!wrapCtx || breakerState.regionExhausted) return;
  const lineIndex = breakerState.physicalLineIndex;
  const breakProbe = windowProbeHeight(operationState, lineIndex);
  if (breakProbe === undefined) return;
  const line = breakerState.lines.at(-1)!;
  // The physical edges of the window the break's region was placed in, and
  // of the band its physical line was placed on (kept across the line's
  // fragments). lineXOffset/lineMaxWidth are first-line-indent relative and
  // the current band depends on isFirst, which a fragment has cleared.
  const regionLeft = breakerState.lineWindowLeftPt;
  const regionRight = breakerState.lineWindowRightPt;
  const bandLeft = breakerState.lineBandLeftPt;
  const bandRight = breakerState.lineBandRightPt;
  if (regionLeft === undefined || regionRight === undefined
    || bandLeft === undefined || bandRight === undefined) return;
  const query = {
    clear,
    breakLineTopYPt: line.topY ?? breakerState.currentLineTopY,
    breakLineProbeHeightPt: breakProbe,
    breakLineXPt: bandLeft,
    breakLineWidthPt: bandRight - bandLeft,
    breakRegionLeftPt: regionLeft,
    breakRegionRightPt: regionRight,
    columnXPt: wrapCtx.columnXPt,
    columnWidthPt: wrapCtx.columnWidthPt,
  } as const;
  let action: ClearBreakAction;
  if (wrapCtx.lineWindow) {
    if (!wrapCtx.clearBreak) return;
    action = wrapCtx.clearBreak(query);
  } else {
    action = classifyClearBreak(preparedFloatWrap ?? prepareFloatWrap(wrapCtx.floats), query, {
      xLeftPt: wrapCtx.referenceXPt ?? wrapCtx.paraX,
      xRightPt: (wrapCtx.referenceXPt ?? wrapCtx.paraX) + (wrapCtx.referenceWidthPt ?? maxWidth),
      readingDirection: wrapCtx.readingDirection ?? (baseRtl ? 'rtl' : 'ltr'),
    });
  }
  if (action === 'sameLine') {
    // The next region of the break's line, as after a soft wrap at the
    // region's end.
    breakerState.fragmentCursor = {
      topY: query.breakLineTopYPt, left: regionLeft, right: regionRight,
    };
  } else if (action === 'nextLine') {
    // The next line's window search applies the clear (placeLineWindow).
    breakerState.pendingClear = clear;
  }
}

/** WORD_RUBY_ALIGN_PLACEMENT: only a cell its guide widens leaves the
 * snapToChars script block; an unwidened ruby base is ordinary text of its
 * script and shares its block's allocation. */
function rubyCellWidened(operationState: PassOperationState, s: LayoutTextSeg): boolean {
  if (!s.rubyGroup) return false;
  const cell = performRubyCell(operationState, s);
  return cell !== undefined && cell.advancePx > cell.basePx;
}

type SnapBlockSummary = Pick<SnapBlockState, 'kind' | 'naturalWidthPx' | 'allocatedWidthPx'>;

/** One text piece's allocation on the snapToChars character grid. */
interface SnapPlacement {
  readonly kind: SnapBlockState['kind'] | 'eastAsia';
  /** The advance the piece adds to its line. */
  readonly advancePx: number;
  /** The piece's own width and pads. */
  readonly measuredPx: number;
  readonly leadingPadPx: number;
  readonly trailingPadPx: number;
  /** The open script block after the piece. */
  readonly block: SnapBlockSummary | null;
  /** East Asian pieces: the per-cluster cells the allocation was summed from. */
  readonly clusterCells?: readonly SnapGridClusterCells[];
  /** The piece joins the open block: the block's slack is re-divided, its
   * first member takes this leading pad and its last gives up its trailing
   * pad to the piece. */
  readonly joinedLeadingPadPx?: number;
}

/** `word-snap-to-chars-script-block-allocation`: the allocation of the text
 * piece `s` placed after the open script block `block`, or undefined off the
 * grid. This one function is both the admission width (read prospectively)
 * and the placement performAddToLine commits, so the two cannot differ.
 * WORD_RUBY_ALIGN_PLACEMENT: only a ruby cell its guide widens leaves the
 * script blocks; an unwidened ruby base is ordinary text of its script. */
function snapPlacement(
  operationState: PassOperationState,
  block: SnapBlockSummary | null,
  s: LayoutTextSeg,
  naturalWidth: number,
): SnapPlacement | undefined {
  const { snapPitchPx, eastAsianSnapCellCount, characterGrid } = operationState;
  const kind = snapPitchPx == null ? null : snapToCharsClass(s, characterGrid);
  if (!kind || snapPitchPx == null) return undefined;
  if (rubyCellWidened(operationState, s)) {
    // A widened ruby piece takes its own allocation plus its share of the
    // cell's widening, which is whole cells. A widened Latin base keeps its
    // natural box, the one its guide was compared with.
    const share = rubyPieceWideningPx(s, performRubyCell(operationState, s));
    const baseNatural = naturalWidth - share;
    const clusterCells = kind === 'eastAsia' ? performEastAsianSnapClusterCells(operationState, s) : undefined;
    const allocated = kind === 'latin' ? baseNatural
      : snapToCharsAllocatedWidthPx(baseNatural, kind, snapPitchPx,
        clusterCells ? snapCellTotal(clusterCells) : eastAsianSnapCellCount(s));
    const advancePx = allocated + share;
    return {
      ...(clusterCells ? { clusterCells } : {}),
      kind, advancePx, measuredPx: advancePx, leadingPadPx: 0,
      trailingPadPx: advancePx - baseNatural - rubyBaseOffsetPx(s), block: null,
    };
  }
  if (kind === 'eastAsia') {
    // One allocation: its total sizes the piece and its clusters are retained.
    const clusterCells = performEastAsianSnapClusterCells(operationState, s);
    const advancePx = snapToCharsAllocatedWidthPx(naturalWidth, kind, snapPitchPx, snapCellTotal(clusterCells));
    return {
      clusterCells,
      kind, advancePx, measuredPx: advancePx, leadingPadPx: 0,
      trailingPadPx: advancePx - naturalWidth, block: null,
    };
  }
  const joins = block?.kind === kind;
  const combinedNatural = (joins ? block.naturalWidthPx : 0) + naturalWidth;
  const combinedAllocated = snapToCharsAllocatedWidthPx(combinedNatural, kind, snapPitchPx);
  const slack = combinedAllocated - combinedNatural;
  const leading = kind === 'latin' ? slack / 2 : 0;
  const trailing = slack - leading;
  const next = { kind, naturalWidthPx: combinedNatural, allocatedWidthPx: combinedAllocated };
  return joins
    ? {
      kind, advancePx: combinedAllocated - block.allocatedWidthPx, measuredPx: naturalWidth + trailing,
      leadingPadPx: 0, trailingPadPx: trailing, block: next, joinedLeadingPadPx: leading,
    }
    : {
      kind, advancePx: combinedAllocated, measuredPx: combinedAllocated,
      leadingPadPx: leading, trailingPadPx: trailing, block: next,
    };
}

/** WORD_RUBY_ALIGN_PLACEMENT: the advance the pieces of a ruby cell commit
 * together, placed one after another from the line's open script block. */
export function performProspectiveCellAdvance(
  operationState: PassOperationState,
  pieces: readonly Readonly<{ segment: LayoutTextSeg; naturalPx: number }>[],
): number {
  let block: SnapBlockSummary | null = operationState.breakerState.snapBlock;
  let total = 0;
  for (const { segment, naturalPx } of pieces) {
    const placement = snapPlacement(operationState, block, segment, naturalPx);
    total += placement?.advancePx ?? naturalPx;
    block = placement?.block ?? null;
  }
  return total;
}

export function performProspectiveSnapAdvance(
  operationState: PassOperationState,
  s: LayoutTextSeg,
  naturalWidth: number,
): number {
  return snapPlacement(operationState, operationState.breakerState.snapBlock, s, naturalWidth)?.advancePx
    ?? naturalWidth;
}

/** Where an item lands on a line: what performAddToLine commits for it, and
 * what WORD_KINSOKU_TABLES' line-start measure (performLineStartAdvance)
 * folds over the items a retraction moves. One computation for both, so
 * the measure cannot drift from placement. */
interface LinePlacement {
  /** The width the line's pen advances by. */
  readonly penAdvancePx: number;
  /** The advance the item commits (before a list label's shift). */
  readonly committedPx: number;
  /** Text: its width with the automatic gap and the seam pair it takes
   * there, before a character grid allocates it. */
  readonly widthPx: number;
  /** Text with an automatic gap: the gap it takes there. */
  readonly autoSpaceLeadingPx?: number;
  /** Text: the WORD_KERNED_SPACE_PAIRS seam pair it takes there. */
  readonly seamPairPx: number;
  /** Text on a snapToChars grid: its natural width and allocation. */
  readonly naturalPx: number;
  readonly snap?: SnapPlacement;
  /** The open script block after the item. */
  readonly block: SnapBlockSummary | null;
}

/** The placement of `s`, `w` wide as fitted (with the automatic gap and the
 * seam pair its fields record as applied), after `previous`, the item
 * ending the line (none at a line start), with the open script block
 * `block`. Reads only: performAddToLine commits it. */
function linePlacement(
  operationState: PassOperationState,
  s: LayoutSeg,
  w: number,
  previous: LayoutSeg | undefined,
  block: SnapBlockSummary | null,
): LinePlacement {
  if (!('text' in s)) {
    return { penAdvancePx: labelPenAdvance(s, w), committedPx: w, widthPx: w, seamPairPx: 0, naturalPx: w, block: null };
  }
  let width = w;
  let autoSpaceLeadingPx: number | undefined;
  if (s.autoSpaceBeforePt !== undefined) {
    // The gap the segment applies at placement: the same-line value after
    // text, nothing at a line start. Keeps the committed width and the
    // retained glyph shift in agreement.
    const applied = leadingAutoSpacePx(operationState, s);
    autoSpaceLeadingPx = previous !== undefined && 'text' in previous && operationState.characterGrid?.type !== 'snapToChars'
      ? (s.autoSpaceLeadingPx ?? s.autoSpaceBeforePt * operationState.scale)
      : 0;
    width += autoSpaceLeadingPx - applied;
  }
  // WORD_KERNED_SPACE_PAIRS: the cross-space pair against the actual
  // predecessor, so every placement path (a fitted width, a fresh line
  // after a pre-flush, a re-measured box) commits the same width that
  // retained paint shifts the glyph origin by.
  const appliedPair = s.leadingWordBoundaryPx ?? 0;
  const seamPairPx = seamPairAdvance(operationState, previous, s, width - appliedPair);
  width += seamPairPx - appliedPair;
  const naturalPx = s.snapGridNaturalWidthPx ?? width;
  const snap = snapPlacement(operationState, block, s, naturalPx);
  const committedPx = snap?.advancePx ?? width;
  return {
    penAdvancePx: labelPenAdvance(s, committedPx), committedPx, widthPx: width,
    ...(autoSpaceLeadingPx !== undefined ? { autoSpaceLeadingPx } : {}),
    seamPairPx, naturalPx, ...(snap ? { snap } : {}), block: snap?.block ?? null,
  };
}

/** WORD_KINSOKU_TABLES: the width each text item was placed with
 * (performAddToLine's `w`, the fitted width linePlacement starts from),
 * before any later change to its measured width (compressed spaces a line
 * materializes), for performLineStartAdvance. */
const placedFitWidth = new WeakMap<LayoutTextSeg, number>();

/** An end- or centre-aligned list label starts its width (or half of it)
 * before the label position, so the pen advances only by the rest. */
function labelPenAdvance(s: LayoutSeg, committedPx: number): number {
  return ('text' in s || 'imagePath' in s) && (s.listLabel === 'end' || s.listLabel === 'center')
    ? committedPx * (s.listLabel === 'end' ? 0 : 0.5) : committedPx;
}

export function performAddToLine(
  operationState: PassOperationState,
  s: LayoutTextSeg | LayoutImageSeg | LayoutMathSeg | LayoutTabSeg,
  w: number,
  h: number,
  asc: number,
  desc: number,
) {
  const {
    breakerState,
    materializeLatinSpaceCompression,
    snapPitchPx,
    effectiveFontPx,
    eastAsianSnapCellCount,
    ctx,
    scale,
    fontFamilyClasses,
    characterGrid,
  } = operationState;

  // A refused WORD_JUSTIFIED_INTERWORD_COMPRESSION unit ends with its last
  // member, however that member reaches the line (a space after an ideograph
  // bypasses the compression path), so later units stay eligible.
  const admission = breakerState.mayRetractLine
    ? captureLineAdmission(breakerState, h, asc, desc) : undefined;
  const penBeforePx = breakerState.currentWidth;
  if (breakerState.justifiedUnitEnd === s) breakerState.justifiedUnitEnd = undefined;
  const whole = 'text' in s ? wholeOverlongRest(s) : undefined;
  if (whole !== undefined) {
    // The piece placed whole takes the rest of its source with it.
    const own = performTextSegmentBox(operationState, s as LayoutTextSeg);
    const box = performTextSegmentBox(operationState, whole);
    w += box.width - own.width;
    h = Math.max(h, box.height);
    asc = Math.max(asc, box.ascent);
    desc = Math.max(desc, box.descent);
    whole.measuredWidth = w;
    s = whole;
  }
  const placed = linePlacement(operationState, s, w, breakerState.currentLine.at(-1), breakerState.snapBlock);
  const committedWidth = placed.committedPx;
  if ('text' in s) {
    if (perLanguageTables(operationState.lineEdgeRules)) placedFitWidth.set(s, w);
    if (placed.autoSpaceLeadingPx !== undefined) s.autoSpaceLeadingPx = placed.autoSpaceLeadingPx;
    s.leadingWordBoundaryPx = placed.seamPairPx === 0 ? undefined : placed.seamPairPx;
    w = placed.widthPx;
    const naturalWidth = placed.naturalPx;
    const placement = placed.snap;
    if (placement) {
      const open = breakerState.snapBlock;
      if (placement.joinedLeadingPadPx !== undefined && open) {
        open.first.measuredWidth += placement.joinedLeadingPadPx - (open.first.snapGridLeadingPadPx ?? 0);
        open.first.snapGridLeadingPadPx = placement.joinedLeadingPadPx;
        open.last.measuredWidth -= open.last.snapGridTrailingPadPx ?? 0;
        open.last.snapGridTrailingPadPx = 0;
      }
      s.snapGridClass = placement.kind;
      s.snapGridClusterCells = placement.clusterCells;
      s.snapGridNaturalWidthPx = naturalWidth;
      s.snapGridCellPitchPx = snapPitchPx!;
      s.snapGridLeadingPadPx = placement.leadingPadPx;
      s.snapGridTrailingPadPx = placement.trailingPadPx;
      s.measuredWidth = placement.measuredPx;
      breakerState.snapBlock = placement.block
        ? { ...placement.block, first: placement.joinedLeadingPadPx !== undefined && open ? open.first : s, last: s }
        : null;
    } else {
      s.snapGridClass = undefined;
      s.snapGridClusterCells = undefined;
      s.snapGridLeadingPadPx = undefined;
      s.snapGridTrailingPadPx = undefined;
      s.snapGridCellPitchPx = undefined;
      s.measuredWidth = w;
      breakerState.snapBlock = null;
    }
  } else {
    breakerState.snapBlock = null;
  }
  const followedGap = trailingLatinGap(breakerState);
  commitMixedLineItem(breakerState, s, scale, operationState.characterGrid);
  if (!breakerState.lineHasInk && !isTopLineInkless(s)) breakerState.lineHasInk = true;
  breakerState.currentWidth += placed.penAdvancePx;
  breakerState.lineLabelShiftPx += committedWidth - placed.penAdvancePx;
  // The admission-only capability builds its prefix at the first actual
  // contraction test. Once acquired it follows committed additions exactly;
  // the default full-plan capability retains eager expansion acquisition.
  if (justifiedCompressionApplies(operationState)
    && (!operationState.justifiedCompressionAdmissionOnly || breakerState.justifiedGapModel !== undefined)) {
    const previous = breakerState.justifiedGapModel;
    breakerState.justifiedGapModel = previous?.segmentCount === breakerState.currentLine.length - 1
      ? lineGapModel([gapSegment(operationState, s)], previous, false)
      : lineGapModel(breakerState.currentLine.map(item => gapSegment(operationState, item)), undefined, false);
  }
  if ('isTab' in s) {
    // Only the spaces after a line's last tab give way.
    materializeLatinSpaceCompression();
    breakerState.latinFirstGap = breakerState.latinLineGaps.length;
    breakerState.latinLineRoomPx = 0;
  } else if (!('text' in s) || isInklessLineItem(s)) {
    // A picture or formula fixes the spaces beside it, not those of the line.
  } else if (latinSpacePieceEligible(s)) {
    if (followedGap !== undefined) {
      followedGap.roomPx = latinGapRoomPx(followedGap, s, placed.seamPairPx);
      breakerState.latinLineRoomPx += followedGap.roomPx;
    }
    if (s.latinNaturalTrailingSpacePx !== undefined) {
      const spaces = trailingSpaceCount(s.text);
      breakerState.latinLineGaps.push({
        piece: s,
        spaces,
        overFloorPx: latinSpaceOverFloorPx(operationState, s, s.latinNaturalTrailingSpacePx, spaces),
        roomPx: 0,
      });
    }
  } else {
    materializeLatinSpaceCompression();
    breakerState.latinLineEligible = false;
  }
  addLineMetrics(operationState, s, h, asc, desc);
  if (admission) recordLineAdmission(breakerState, admission, penBeforePx);
}

/** WORD_POSITIONED_RUN_LINE_BOX: a run with ruby counts in its line where it
 * would stand without a w:position. */
function positionMovesLineBox(s: LayoutTextSeg): boolean {
  return s.positionExtendsLineBox !== false
    && (rubyCellOf(s) === undefined || rubyUsesVerticalLine(s));
}
/** WORD_SUPERSCRIPT_LINE_BOX, and small capitals (§17.3.2.33): the reduced
 * glyphs take the line of the run's own size. */
function lineCountsFullSize(s: LayoutTextSeg): boolean {
  return s.vertAlign ? s.textLayoutService?.libreOfficeLineBoxes !== true : s.smallCaps === true;
}
const LINE_SPACES_RE = /^[ \u2002\u3000]+$/u;
/** Spaces alone (WORD_SPACE_LINE_HEIGHT). */
export function isLineSpace(s: LayoutTextSeg): boolean {
  return LINE_SPACES_RE.test(s.text) && !rubyCellOf(s) && s.textLayoutService?.libreOfficeLineBoxes !== true;
}
/** Tabs and spaces take no part in the position that the items of a line share. */
export function sharesNoPosition(s: LayoutTextSeg | LayoutImageSeg | LayoutMathSeg | LayoutTabSeg): boolean {
  return 'isTab' in s || ('text' in s && isLineSpace(s));
}

/** Union one item's vertical contribution into the open line. */
function addLineMetrics(
  operationState: PassOperationState,
  s: LayoutTextSeg | LayoutImageSeg | LayoutMathSeg | LayoutTabSeg,
  h: number,
  asc: number,
  desc: number,
): void {
  const { breakerState, effectiveFontPx, ctx, scale, fontFamilyClasses } = operationState;
  // What w:position moved the item's box by.
  const movedPx = 'text' in s && positionMovesLineBox(s) ? (s.position ?? 0) * scale : 0;
  // WORD_ANCHOR_LINE_HEIGHT: a floating object's anchor adds nothing beside
  // other content, before or after it.
  if ('text' in s && s.floatingAnchor === true) {
    if (breakerState.lineHeight > 0 && !breakerState.lineAnchorMetrics) return;
    breakerState.lineAnchorMetrics = true;
  } else {
    const anchorsOnly = breakerState.lineAnchorMetrics;
    if (anchorsOnly) resetLineExtents(operationState);
    // WORD_TAB_BESIDE_TEXT_LINE_HEIGHT: a tab adds nothing beside other
    // content, before or after it. LibreOffice sizes a line with its tabs.
    if ('isTab' in s) {
      if (s.textOwnedLineBox !== true && !breakerState.lineTabMetrics) {
        if (breakerState.lineHasVisibleMetrics && !anchorsOnly) return;
        breakerState.lineTabMetrics = breakerState.lineHeight === 0;
      }
    } else if (breakerState.lineTabMetrics) {
      discardLineBoxes(operationState);
    }
  }
  // WORD_SPACE_LINE_HEIGHT: beside other content, before or after it, a space
  // adds nothing.
  if ('isTab' in s) {
    // A tab makes the line alone or not at all (above).
  } else if ('text' in s && isLineSpace(s)) {
    if (breakerState.lineHasContent) return;
    if (breakerState.lineHeight === 0) breakerState.lineSpaceMetrics = true;
  } else if (!('text' in s) || s.text !== '') {
    if (breakerState.lineSpaceMetrics) discardLineBoxes(operationState);
    breakerState.lineSpaceMetrics = false;
    breakerState.lineHasContent = true;
  }
  if (h > breakerState.lineHeight) breakerState.lineHeight = h;
  if ('imagePath' in s && s.inlinePicture === true) {
    breakerState.lineHasInlinePicture = true;
    breakerState.lineObjectBaselineMinimum = Math.max(breakerState.lineObjectBaselineMinimum,
      (s.objectRunBaselineMinimumPx ?? 0) * scale);
    breakerState.lineObjectAdvanceMinimum = Math.max(breakerState.lineObjectAdvanceMinimum,
      (s.objectRunAdvanceMinimumPx ?? 0) * scale);
    breakerState.linePictureMarkSingle = Math.max(
      breakerState.linePictureMarkSingle,
      (s.paragraphMarkSinglePx ?? 0) * scale,
    );
  }
  if (asc > breakerState.lineAscent) breakerState.lineAscent = asc;
  if (desc > breakerState.lineDescent) breakerState.lineDescent = desc;
  // The same box without the item's own w:position; of an equation, the line
  // of its font (WORD_EQUATION_LINE_BOX).
  const equationEm = 'math' in s && s.mathMetadata && s.mathMetadata.available !== false
    ? s.fontSize * scale : undefined;
  if (equationEm !== undefined) breakerState.lineHasEquation = true;
  const unmovedAscent = equationEm === undefined ? asc - movedPx : equationEm * SYNTHETIC_ASCENT_EM;
  const unmovedDescent = equationEm === undefined ? desc + movedPx : equationEm * SYNTHETIC_DESCENT_EM;
  if (unmovedAscent > breakerState.lineUnmovedAscent) breakerState.lineUnmovedAscent = unmovedAscent;
  if (unmovedDescent > breakerState.lineUnmovedDescent) breakerState.lineUnmovedDescent = unmovedDescent;
  if (desc > breakerState.lineSignedDescent) breakerState.lineSignedDescent = desc;
  if (asc > breakerState.lineSignedAscent) breakerState.lineSignedAscent = asc;
  const paintsInlineInk = !('text' in s) || s.metricOnly !== true;
  if (paintsInlineInk) {
    breakerState.lineHasVisibleMetrics = true;
    if (asc > breakerState.lineVisibleAscent) breakerState.lineVisibleAscent = asc;
    if (desc > breakerState.lineVisibleDescent) breakerState.lineVisibleDescent = desc;
  }
  // Grid-count height for docGrid cell allocation (§17.6.5). Only East Asian
  // TEXT (and tall inline objects) drives the count — a Latin run keeps its
  // natural height and is NOT cell-rounded, so it must not contribute (its
  // substituted Canvas box would otherwise inflate the count). An EA text run
  // counts from its DESIGN height when tabled, else the deterministic Word FE
  // 1.3em fallback; an image/math object counts its measured box. The line's
  // value is the max.
  let segGridCount = 0;
  if (!('isTab' in s) && !('imagePath' in s) && !('math' in s)) {
    const ts = s as LayoutTextSeg;
    if (rubyCellOf(ts)) breakerState.lineHasRuby = true;
    const metricEastAsian = ts.metricEastAsian === true || EAST_ASIAN_RE.test(ts.text);
    if (!breakerState.lineEastAsian && metricEastAsian) breakerState.lineEastAsian = true;
    // Prefer the selected resource's single-line height. Without admitted
    // geometry, the generic East Asian grid fallback remains authoritative.
    // Small caps (non-super/sub) keep the FULL run size here so the line box
    // follows the run size, not the 2pt-reduced glyphs (§17.3.2.33).
    const intendedEm = lineCountsFullSize(ts) ? ts.fontSize * scale : effectiveFontPx(ts);
    // The OpenType code-page class selects the general line ratio even for
    // Latin text. This script hint selects an optional East-Asian-specific
    // floor and grid-cell counting; ruby keeps its measured annotation box.
    const segScriptHint = metricEastAsian && !rubyCellOf(ts);
    const nativeRatio =
      ts.resolvedLineHeightRatio == null
        ? nativeCanvasLineRatio(
            ctx,
            fontFamilyClasses,
            ts.fontRoute,
            ts.fontFamily,
            ts.bold ? 700 : 400,
            ts.italic ? 'italic' : 'normal',
            ts.text,
          )
        : null;
    const horizontalDesignIntended =
      ts.textBoxLineFloor && rubyCellOf(ts)
        ? 0
        : Math.max(
            segmentIntendedSingleLinePx(ts, intendedEm, segScriptHint),
            ts.textBoxLineFloor || (ts.metricEastAsian === true && ts.ownFaceGridCells !== true)
              ? segmentEastAsiaFloorSingleLinePx(ts, intendedEm, segScriptHint)
              : 0,
          );
    // WORD_VERTICAL_LINE_CENTRED_BOX: a vertical run's single line adds its
    // measured fraction of the em to the horizontal design single line.
    let designIntended = horizontalDesignIntended > 0 ? horizontalDesignIntended : 0;
    let nativeIntended = nativeRatio == null ? 0 : nativeRatio * intendedEm;
    if (ts.verticalRun || ts.tateChuYoko || ts.verticalFrameRun) {
      const farEast = verticalFarEastClass(ts);
      if (designIntended > 0) designIntended = wordVerticalSingleLinePx(designIntended, intendedEm, farEast, scale);
      if (nativeRatio != null) nativeIntended = wordVerticalSingleLinePx(nativeIntended, intendedEm, farEast, scale);
    }
    // WORD_VERTICAL_LINE_CENTRED_BOX: on a line grid a vertical line of text
    // without East Asian characters takes whole cells from its design single
    // line in either code-page class.
    if (paintsInlineInk && !metricEastAsian && !rubyCellOf(ts)
      && (ts.resolvedLatinGridCellAllocation === true || Boolean(ts.verticalRun || ts.tateChuYoko))) {
      breakerState.lineLatinGridCountSingle = Math.max(breakerState.lineLatinGridCountSingle, designIntended);
    }
    const intended = Math.max(designIntended, nativeIntended);
    if (intended > breakerState.lineIntendedSingle) breakerState.lineIntendedSingle = intended;
    if (paintsInlineInk && intended > breakerState.lineVisibleIntendedSingle) {
      breakerState.lineVisibleIntendedSingle = intended;
    }
    // Only East Asian text is cell-rounded. The native Canvas probe can
    // establish a browser-selected font box for ordinary auto lines, but it
    // cannot establish Word's Far-East design height or OS/2 code-page class.
    // For an untabled tuple retain the documented 1.3em grid fallback;
    // parsed resource/reference design metrics still take precedence.
    // Latin text under useFELayout (WORD_USE_FE_LAYOUT_INHERITED_GRID_MINIMUM)
    // counts from its own face's single line, measured if need be.
    if (segScriptHint) segGridCount = ts.ownFaceGridCells === true ? intended || asc + desc
      : eastAsianGridCountSinglePx(designIntended, intendedEm);
  } else if (!('isTab' in s)) {
    // Image/math object: a tall inline object sizes the line's cells too.
    segGridCount = asc + desc;
  }
  if (segGridCount > breakerState.lineGridCountSingle)
    breakerState.lineGridCountSingle = segGridCount;
}

/** WORD_SPACE_LINE_HEIGHT, too: spaces before a manual break.
 * A tab sizes a line with other content by its em box only (the content's
 * face decides the line). A line of tabs alone has no other content: replace
 * the em boxes with the box of a character of each run (§17.3.1.33), which
 * WORD_TAB_ONLY_LINE_MARK_HEIGHT gives a wrapped line, or of the run of the
 * manual break that ends the line. measureParagraph gives the paragraph's last
 * line its mark's box instead. A list label's separator tab adds no metrics to
 * its line, and an item without run fonts (w:ptab, a tab before a page or
 * column break) that no manual break follows, or one with a producer's own box
 * (LIBREOFFICE_FONT_LINE_BOX), keeps the box it has.
 *
 * The line is the physical one: every fragment a float splits it into counts.
 * A later fragment may still bring other content, so the em boxes the line
 * accumulated are returned for `performFlush` to restore after publishing. */
function sizeTabOnlyLine(operationState: PassOperationState): Partial<PassOperationState['breakerState']> | undefined {
  const { breakerState } = operationState;
  const { currentLine, lines, physicalLineIndex } = breakerState;
  const tabs: LayoutTabSeg[] = [];
  let spaces = false;
  let fragment: readonly LayoutSeg[] | undefined = currentLine;
  for (let index = lines.length; fragment !== undefined;) {
    for (const s of fragment) {
      if ('text' in s && s.floatingAnchor === true) continue;
      // A manual break sizes a line of spaces too (WORD_SPACE_LINE_HEIGHT).
      if (breakerState.breakCharacter && 'text' in s && s.listLabel === undefined && isLineSpace(s)) {
        spaces = true;
        continue;
      }
      if (!('isTab' in s) || !(s.runCharacter || breakerState.breakCharacter) || s.listLabel !== undefined) return undefined;
      tabs.push(s);
    }
    index -= 1;
    fragment = lines[index]?.physicalLineIndex === physicalLineIndex ? lines[index]!.segments : undefined;
  }
  if (tabs.length === 0 && !spaces) return undefined;
  const { lineHeight, lineAscent, lineDescent, lineSignedAscent, lineSignedDescent, lineIntendedSingle,
    lineGridCountSingle, lineLatinGridCountSingle, lineVisibleAscent, lineVisibleDescent, lineVisibleIntendedSingle,
    lineEastAsian, lineTabMetrics, lineSpaceMetrics, lineHasContent, lineUnmovedAscent, lineUnmovedDescent } = breakerState;
  breakerState.lineHeight = breakerState.lineAscent = breakerState.lineDescent = 0;
  breakerState.lineSignedAscent = breakerState.lineSignedDescent = Number.NEGATIVE_INFINITY;
  breakerState.lineVisibleAscent = breakerState.lineVisibleDescent = 0;
  // A manual break ends the line as a character of its own run.
  const characters = breakerState.breakCharacter ? [breakerState.breakCharacter]
    : tabs.filter((tab, index) => index === 0 || tab.sourceRunIndex === undefined
      || tab.sourceRunIndex !== tabs[index - 1]!.sourceRunIndex).map((tab) => tab.runCharacter!);
  for (const characterOf of characters) {
    const character = characterOf();
    const box = performTextSegmentBox(operationState, character);
    addLineMetrics(operationState, character, box.height, box.ascent, box.descent);
  }
  return { lineHeight, lineAscent, lineDescent, lineSignedAscent, lineSignedDescent, lineIntendedSingle,
    lineGridCountSingle, lineLatinGridCountSingle, lineVisibleAscent, lineVisibleDescent, lineVisibleIntendedSingle,
    lineEastAsian, lineTabMetrics, lineSpaceMetrics, lineHasContent, lineUnmovedAscent, lineUnmovedDescent };
}

/** Admit a metric-only picture-bullet marker that takes no width or segment
 * slot: `performFlush` unions its height into the line's ascent, visible box
 * and line-grid cell count, and the line takes inline-picture leading from
 * its own text single line. */
export function performAdmitLineMetric(
  operationState: PassOperationState,
  s: LayoutImageSeg,
  h: number,
  asc: number,
): void {
  const { breakerState, scale } = operationState;
  // Held apart from the content box so that a line without other content
  // (a leading break) keeps its synthesized font box; `performFlush` unions it.
  breakerState.lineMarkerHeight = Math.max(breakerState.lineMarkerHeight, h);
  breakerState.lineMarkerAscent = Math.max(breakerState.lineMarkerAscent, asc);
  breakerState.linePictureMarkSingle = Math.max(
    breakerState.linePictureMarkSingle,
    (s.paragraphMarkSinglePx ?? 0) * scale,
  );
}

export function performSegNaturalAdvance(
  operationState: PassOperationState,
  s: LayoutTextSeg,
): number {
  const { measureText, verticalInkExtra, scale, characterGrid } = operationState;
  return segAdvanceWidth(
    s,
    measureText(s).width + verticalInkExtra(s, s.text),
    characterGrid,
    scale,
    condensedNaturalClusters(operationState, s, s.text),
  ) + leadingAutoSpacePx(operationState, s)
    + (s.rubyGroup ? rubyPieceWideningPx(s, performRubyCell(operationState, s)) : 0);
}

/** WORD_RUBY_ALIGN_PLACEMENT: the one cell geometry of the ruby run `s` is a
 * piece of, computed once from the base pieces' laid-out advances, the
 * guide's units, the raise and the guide's head extent. */
export function performRubyCell(
  operationState: PassOperationState,
  s: LayoutTextSeg,
): RubyCellGeometry | undefined {
  const group = s.rubyGroup;
  if (!group) return undefined;
  const {
    scale, ctx, fontFamilyClasses, characterGrid, measureText, verticalInkExtra,
    snapPitchPx, eastAsianSnapCellCount, verticalGlyphMeasurement,
  } = operationState;
  if (group.cell?.scale === scale) return group.cell;
  const first = group.pieces[0]!;
  const ruby = group.ruby;
  const rubyPx = ruby.fontSizePt * scale;
  const verticalLine = rubyUsesVerticalLine(first);
  const verticalGuideSinglePx = (guideFaces: readonly RubyGuideFaceBox[] | undefined): number =>
    guideFaces === undefined || guideFaces.length === 0
      ? wordVerticalSingleLinePx(verticalDesignBoxPerEm(operationState, first) * rubyPx, rubyPx,
        verticalFarEastClass(first), scale)
      : guideFaces.reduce((tallest, face) => Math.max(tallest, wordVerticalSingleLinePx(face.boxPerEm * rubyPx, rubyPx,
        face.farEast ?? EAST_ASIAN_RE.test(face.text), scale)), 0);
  // A later piece's automatic East Asian gap lies inside the base
  // (WORD_EAST_ASIAN_AUTO_SPACE); the first piece takes none.
  const naturalBasePx = (piece: LayoutTextSeg) => segAdvanceWidth(
    piece,
    measureText(piece).width + verticalInkExtra(piece, piece.text),
    characterGrid,
    scale,
    condensedNaturalClusters(operationState, piece, piece.text),
  ) + (piece === first ? 0 : leadingAutoSpacePx(operationState, piece));
  const snapKind = (piece: LayoutTextSeg) => snapPitchPx != null && piece.text.length > 0
    ? snapToCharsClass(piece, characterGrid) : null;
  return rubyCellGeometry(s, {
    scale,
    // The box its guide is aligned on (rubyGuideOriginsPx): an East Asian
    // base's whole cells, a Latin base's own glyphs, which share their
    // script block's cells unless the guide widens them.
    baseAdvancePx: (piece) => {
      const natural = naturalBasePx(piece);
      return snapKind(piece) === 'eastAsia'
        ? snapToCharsAllocatedWidthPx(natural, 'eastAsia', snapPitchPx!, eastAsianSnapCellCount(piece))
        : natural;
    },
    fallbackGuideAdvancePx: (text) => {
      const previousFont = ctx.font;
      try {
        ctx.font = buildFont(first.bold, first.italic, rubyPx,
          first.fontFamily, fontFamilyClasses, first.fontRoute);
        return ctx.measureText(text).width;
      } finally {
        ctx.font = previousFont;
      }
    },
    reservePx: rubyAscentReservePx(ruby.fontSizePt, ruby.hpsRaisePt, scale, first, ctx, fontFamilyClasses),
    // WORD_VERTICAL_RUBY_UPRIGHT_GUIDE: half the guide's own vertical single
    // line, the tallest among the faces it selects, each from its own box
    // and its own Far East class. A face without admitted data takes the
    // class of the text it paints, as a base run does (verticalFarEastClass).
    headPx: (guideFaces) => !verticalLine ? rubyPx : verticalGuideSinglePx(guideFaces) / 2,
    // A rightVertical column in a horizontal line is as wide as that line.
    columnAcrossPx: verticalGuideSinglePx,
    verticalLine,
    ...(verticalGlyphMeasurement ? { verticalGlyphMeasurement } : {}),
    ...(first.snapToCharacterGrid !== false && snapPitchPx != null
      && group.pieces.some((piece) => snapKind(piece) !== null) ? { snapPitchPx } : {}),
  });
}

/** A ruby base with an authored hpsRaise keeps its face's design box, the
 * guide only raising the ascent (WORD_RUBY_LINE_ASCENT); without hpsRaise
 * every piece of the cell keeps measured sides. */
function rubyKeepsDesignBox(s: LayoutTextSeg): boolean {
  const cell = rubyCellOf(s);
  return !cell || cell.ruby.hpsRaisePt != null;
}

/** WORD_VERTICAL_LINE_CENTRED_BOX: the base box (per em) a vertical line run
 * is centred on: its admitted design box, else its measured box. */
function verticalDesignBoxPerEm(operationState: PassOperationState, s: LayoutTextSeg): number {
  const emPx = operationState.effectiveFontPx(s);
  if (s.resolvedResourceVerticalMetric
    && s.resolvedDesignAscentRatio != null && s.resolvedDesignDescentRatio != null
    && rubyKeepsDesignBox(s)) {
    return s.resolvedDesignAscentRatio + s.resolvedDesignDescentRatio;
  }
  const corrected = measuredLineMetrics(operationState.measureText(s), s.fontSize * operationState.scale);
  return emPx > 0 ? (corrected.ascent + corrected.descent) / emPx : 0;
}

/** WORD_CONDENSED_SPACING_ADVANCE_FLOOR units for `text` (a slice of `s` at
 * `start`), only when the segment can reach the zero floor. */
function condensedNaturalClusters(
  operationState: Pick<PassOperationState, 'measurement' | 'characterGrid' | 'reservePrefixWork'>,
  s: LayoutTextSeg,
  text: string,
  start = 0,
): CondensedAdvanceUnits | undefined {
  const { measurement, characterGrid, reservePrefixWork } = operationState;
  return measurement.condensedAdvanceUnits(s, text, start, characterGrid, reservePrefixWork);
}

/** The committed line's last item is text: a following segment's automatic
 * gap is then on the same line as its partner (assignment already requires
 * the partner to be the immediately preceding text). */
/** The last character of the text item that ends `line`, if one does. */
export function lineEndCharacter(line: readonly object[]): string | undefined {
  const last = line.at(-1);
  return last !== undefined && 'text' in last && typeof last.text === 'string'
    ? lastCharacterOf(last.text) : undefined;
}

export function lineEndsWithText(line: readonly LayoutSeg[]): boolean {
  const last = line.at(-1);
  return last !== undefined && 'text' in last;
}

/** The piece's allocation on a line it starts (no open script block). */
export function performStandaloneSnapAdvance(
  operationState: PassOperationState,
  s: LayoutTextSeg,
  naturalWidth: number,
): number {
  if (s.text.length === 0) return naturalWidth;
  return snapPlacement(operationState, null, s, naturalWidth)?.advancePx ?? naturalWidth;
}

export function performSegAdvance(operationState: PassOperationState, s: LayoutTextSeg): number {
  const { segNaturalAdvance, standaloneSnapAdvance } = operationState;
  return standaloneSnapAdvance(s, segNaturalAdvance(s));
}

/** The natural advances of the prefixes of one segment, which fitting, the
 * punctuation rules and the split each ask for again. A line is fitted segment
 * by segment, so one is remembered at a time; a pass owns it. */
export interface PrefixAdvances {
  segment: LayoutTextSeg | undefined;
  /** The only input of a prefix's advance that a pass changes on a segment
   * (its automatic gap is added to what is remembered). */
  compressions: LayoutTextSeg['punctuationCompressions'];
  readonly widths: Map<string, number>;
}

/** Resource bound: the prefixes of one segment remembered at a time. */
const PREFIX_ADVANCE_LIMIT = 256;

export function performStrNaturalAdvance(
  operationState: PassOperationState,
  prefixes: PrefixAdvances,
  s: LayoutTextSeg,
  text: string,
  retainTrailingPunctuationCompression = false,
): number {
  if (retainTrailingPunctuationCompression && text.length < s.text.length) {
    return sliceNaturalAdvance(operationState, s, text, s.text.length - text.length);
  }
  if (prefixes.segment !== s || prefixes.compressions !== s.punctuationCompressions
    || prefixes.widths.size >= PREFIX_ADVANCE_LIMIT) {
    prefixes.segment = s;
    prefixes.compressions = s.punctuationCompressions;
    prefixes.widths.clear();
  }
  let width = prefixes.widths.get(text);
  if (width === undefined) prefixes.widths.set(text, width = sliceNaturalAdvance(operationState, s, text, 0));
  return width + (text.length > 0 ? leadingAutoSpacePx(operationState, s) : 0);
}

/** The natural advance of `text`, which starts at `from` in `s`, without the
 * automatic gap before it. */
function sliceNaturalAdvance(
  operationState: PassOperationState,
  s: LayoutTextSeg,
  text: string,
  from: number,
): number {
  const { measurement, effectiveFontPx, verticalInkExtra, scale, characterGrid } = operationState;

  const measuredSegment = {
    ...s,
    text,
    // A prefix probe keeps the segment's list: its consumers read only the
    // entries that end inside the probe's text (punctuationCompressionTotalPt,
    // condensedCharacterAdjustments), so no list is copied per probe.
    punctuationCompressions: from === 0 ? s.punctuationCompressions : slicedPunctuationCompressions(
      s,
      from,
      from + text.length,
    ),
  };
  // A suffix whose spaces take per-range width-balance corrections (text
  // crossing language ranges) reads them at its own run-context offset, so
  // its request is rebased to the slice. (Other segments, all text without
  // languages, measure as before languages.)
  if (s.widthBalanceSpaceAdjustmentParts && from > 0 && s.textShapeRequest) {
    measuredSegment.textShapeRequest = sliceTextShapeRequest(s.textShapeRequest, from, from + text.length);
  }
  if (s.textLayoutService && s.textShapeRequest) {
    const shaped = shapeNativeSourceRequest(s.textLayoutService, {
      ...sliceTextShapeRequest(s.textShapeRequest, from, from + text.length),
      fontSizePt: effectiveFontPx(s),
      measure: true,
      clusterGeometry: false,
    });
    return segAdvanceWidth(
      measuredSegment,
      shaped.advancePt + verticalInkExtra(s, text, from),
      characterGrid,
      scale,
      condensedNaturalClusters(operationState, s, text, from),
    );
  }
  const natural = measurement.measureRunText(s, text).width;
  return segAdvanceWidth(
    measuredSegment,
    natural + verticalInkExtra(s, text, from),
    characterGrid,
    scale,
    condensedNaturalClusters(operationState, s, text, from),
  );
}

export function performEastAsianSnapCellCount(
  operationState: PassOperationState,
  s: LayoutTextSeg,
): number {
  return snapCellTotal(performEastAsianSnapClusterCells(operationState, s));
}

function snapCellTotal(clusters: readonly SnapGridClusterCells[]): number {
  return Math.max(1, clusters.reduce((sum, cluster) => sum + cluster.cells, 0));
}

/** §17.6.5 snapToChars: the whole cells each East Asian cluster of `s` takes
 * (its natural advance with any vertical ink growth, rounded up to cells).
 * The per-cluster counts are retained on the segment (snapGridClusterCells)
 * so paint and hit testing place each cluster in the cells the fitter
 * allocated. Ranges are offsets into `s.text`. */
export function performEastAsianSnapClusterCells(
  operationState: PassOperationState,
  s: LayoutTextSeg,
): readonly SnapGridClusterCells[] {
  const { snapPitchPx, measurement, measureText, verticalInkExtra, scale, characterGrid } =
    operationState;

  if (snapPitchPx == null) return [];
  if (s.textLayoutService && s.textShapeRequest && !s.shapedClusters) {
    measureText(s, true);
  }
  const shapedClusters = s.shapedClusters?.length ? s.shapedClusters : null;
  const boundaries =
    shapedClusters == null
      ? [...new Set([0, ...graphemeClusterOffsets(s.text), s.text.length])].sort((a, b) => a - b)
      : null;
  const ranges =
    shapedClusters?.map((cluster) => ({
      start: cluster.range.start,
      end: cluster.range.end,
      advancePx: cluster.advancePt,
    })) ??
    boundaries!.slice(0, -1).map((start, index) => ({
      start,
      end: boundaries![index + 1]!,
      advancePx: undefined,
    }));
  const counted: SnapGridClusterCells[] = [];
  for (const range of ranges) {
    const { start, end } = range;
    if (end <= start) continue;
    const text = s.text.slice(start, end);
    const measuredSegment = {
      ...s,
      text,
      // Cell probes need shape/width metadata only, not cloned marker lists.
      textShapeRequest: s.textShapeRequest
        ? sliceTextShapeRequest(s.textShapeRequest, start, end) : undefined,
      punctuationCompressions: slicedPunctuationCompressions(s, start, end),
    };
    let naturalAdvancePx: number;
    if (range.advancePx != null) {
      naturalAdvancePx = segAdvanceWidth(
        measuredSegment,
        range.advancePx + verticalInkExtra(s, text, start),
        characterGrid,
        scale,
      );
    } else {
      const naturalWidthPx = measurement.measureRunText(s, text).width;
      naturalAdvancePx = segAdvanceWidth(
        measuredSegment,
        naturalWidthPx + verticalInkExtra(s, text, start),
        characterGrid,
        scale,
      );
    }
    counted.push({ start, end, cells: wordSnapToCharsEastAsianCellCount(naturalAdvancePx, snapPitchPx) });
  }
  return counted;
}

export function performStrAdvance(
  operationState: PassOperationState,
  s: LayoutTextSeg,
  text: string,
  retainTrailingPunctuationCompression = false,
): number {
  const { standaloneSnapAdvance, strNaturalAdvance, snapPitchPx, characterGrid } = operationState;
  const natural = strNaturalAdvance(s, text, retainTrailingPunctuationCompression);
  // Off the character grid the natural advance is the allocation.
  if (snapPitchPx == null || snapToCharsClass(s, characterGrid) === null) return natural;
  return standaloneSnapAdvance(measurementProbe(s, text, retainTrailingPunctuationCompression), natural);
}

/** `text` of `s` as a segment of its own for snap-cell acquisition
 * (performStrAdvance). */
function measurementProbe(s: LayoutTextSeg, text: string, retainTrailingPunctuationCompression = false): LayoutTextSeg {
  const start = retainTrailingPunctuationCompression ? s.text.length - text.length : 0;
  return {
    ...s,
    text,
    // Snap-cell acquisition can remeasure this candidate, so it needs the
    // same retained range as strNaturalAdvance, not the parent word request.
    // This is a measurement probe, not an accepted source slice. Keep marker
    // arrays shared: filtering/cloning all optional breaks per candidate prefix
    // makes dense-marker searches allocate quadratically before their quota.
    ...(s.textShapeRequest ? { textShapeRequest: sliceTextShapeRequest(
      s.textShapeRequest, Math.max(0, start), Math.max(0, start) + text.length,
    ) } : {}),
    // A prefix probe keeps the segment's list (see performStrNaturalAdvance).
    punctuationCompressions: start <= 0 ? s.punctuationCompressions : slicedPunctuationCompressions(
      s, start, start + text.length,
    ),
    shapedClusters: text === s.text ? s.shapedClusters : undefined,
  };
}

/** WORD_LATIN_INTERWORD_XAVG_FLOOR governs the spaces of the line `next`
 * joins. */
export function latinSpacesMayNarrow(
  { breakerState, characterGrid, baseRtl, widthPolicy }: Pick<PassOperationState,
    'breakerState' | 'characterGrid' | 'baseRtl' | 'widthPolicy'>,
  next: LayoutTextSeg,
): boolean {
  return !baseRtl &&
    widthPolicy === 'bounded' &&
    characterGrid?.type !== 'snapToChars' &&
    breakerState.latinLineEligible &&
    breakerState.latinLineGaps.length > breakerState.latinFirstGap &&
    latinSpacePieceEligible(next);
}

export function performFitLatinSpaces(
  operationState: PassOperationState,
  next: LayoutTextSeg,
  nextFitWidth: number,
): boolean {
  const { breakerState, availW, fitsMeasuredWidth, strNaturalAdvance } = operationState;
  if (!latinSpacesMayNarrow(operationState, next)) return false;
  const lastGap = trailingLatinGap(breakerState);
  // More spaces of the gap that ends the line hang with it.
  if (lastGap !== undefined && trailingSpaceCount(next.text) === next.text.length) return true;
  const roomPx = breakerState.latinLineRoomPx + (lastGap !== undefined
    ? latinGapRoomPx(lastGap, next, next.leadingWordBoundaryPx ?? 0) : 0);
  if (roomPx <= 0) return false;
  const restored = breakerState.latinAppliedPx;
  const required = Math.max(0, breakerState.currentWidth + restored + nextFitWidth - availW());
  if (
    required > roomPx ||
    !fitsMeasuredWidth(breakerState.currentWidth + restored + nextFitWidth - required, availW()) ||
    (required > 0 && textBeforeWordOverflows(
      breakerState.currentLine, breakerState.currentWidth + restored, availW(), strNaturalAdvance))
  ) {
    return false;
  }
  // Keep aggregate fit width current. Write each retained gap exactly once
  // when the line is finalized, avoiding quadratic work on long lines.
  breakerState.currentWidth += restored - required;
  breakerState.latinAppliedPx = required;
  breakerState.latinAppliedGapCount = breakerState.latinLineGaps.length;
  return true;
}

/** Closed paragraph/layout gates only; no source/content/face taxonomy. */
export function justifiedCompressionApplies(state: Pick<PassOperationState,
  'justifiedCompression' | 'baseRtl' | 'widthPolicy' | 'characterGrid'>): boolean {
  return state.justifiedCompression === true && !state.baseRtl
    && state.widthPolicy === 'bounded'
    && state.characterGrid?.type !== 'snapToChars';
}

function contextualSpaceWidthPx(
  state: Pick<PassOperationState, 'characterGrid' | 'scale'>,
  segment: LayoutTextSeg,
  advancePt: number,
): number {
  return advancePt * charScaleFactor(segment)
    + segLetterSpacingPx(segment, state.characterGrid, state.scale);
}

export function gapSegment(state: Pick<PassOperationState, 'strAdvance' | 'scale' | 'characterGrid'
  | 'lineEndIdeographicSpaceHangs'>, segment: LayoutSeg): GapSegment {
  if ('text' in segment) {
    // §17.3.2.14 owns fixed-width fitText geometry and atomic wrapping.
    // Its interaction with proportional justification is unmeasured: keep
    // the cell and adjacent spaces fixed, as for the existing pitch policy.
    if (segment.fitTextRegionIndex !== undefined) {
      return { widthPx: segment.measuredWidth, spacePx: 0, ...(segmentsHaveRtl([segment]) ? { rtl: true } : {}) };
    }
    let spaceWidths: Map<number, number> | undefined;
    let ideographicSpaceWidths: Map<number, number> | undefined;
    let scalarSpacePx: number | undefined;
    const start = segment.text.indexOf(' ');
    const singleSpace = start >= 0 && segment.text.indexOf(' ', start + 1) < 0;
    const spaceClusters = segment.shapedSpaceClusters ?? segment.shapedClusters;
    // Contextual advances are natural: a half-cell space adds its adjustment.
    const balancedSpacePx = (utf16: number): number => widthBalanceSpaceAdjustmentForTextPt(
      segment, ' ', state.characterGrid, utf16) * state.scale * charScaleFactor(segment);
    if (spaceClusters && !rubyCellOf(segment)) {
      // One contextual space has no index-dependent width: use the existing
      // scalar representation without allocating three temporary Maps. The
      // retained offset is UTF-16, not a codepoint index. No isolated-space
      // measurement substitutes for this authoritative contextual advance.
      if (singleSpace && spaceClusters.length === 1 && spaceClusters[0].range.start === start) {
        const advance = spaceClusters[0].advancePt;
        if (advance === undefined) throw new Error('A text space lacks authoritative cluster geometry');
        scalarSpacePx = contextualSpaceWidthPx(state, segment, advance) + balancedSpacePx(start);
      } else {
        // Preserve arbitrary ordering and last-duplicate-wins. General input
        // remains O(text + clusters), including unequal contextual spaces.
        const advances = new Map(spaceClusters.map(cluster => [cluster.range.start, cluster.advancePt]));
        let utf16 = 0;
        let cpOffset = 0;
        for (const character of segment.text) {
          if (character === ' ') {
            const advance = advances.get(utf16);
            if (advance === undefined) throw new Error('A text space lacks authoritative cluster geometry');
            const width = contextualSpaceWidthPx(state, segment, advance) + balancedSpacePx(utf16);
            if (singleSpace) scalarSpacePx = width;
            else (spaceWidths ??= new Map<number, number>()).set(cpOffset, width);
          }
          utf16 += character.length;
          cpOffset += 1;
        }
      }
    }
    // U+3000 is a text cell for gaps; only the advances of those in the
    // trailing U+0020/U+3000 run are needed, where a line-end U+3000 hangs.
    if (state.lineEndIdeographicSpaceHangs && segment.text.includes('\u3000') && !rubyCellOf(segment)) {
      const characters = [...segment.text];
      let start = segment.text.length;
      for (let off = characters.length - 1; off >= 0 && (characters[off] === ' ' || characters[off] === '\u3000'); off--) {
        start -= 1;
        if (characters[off] !== '\u3000') continue;
        (ideographicSpaceWidths ??= new Map<number, number>()).set(off, state.strAdvance(
          { ...segment, text: '\u3000', ...slicedTextMetadata(segment, start, start + 1) }, '\u3000'));
      }
    }
    const spacePx = scalarSpacePx ?? spaceWidths?.values().next().value ?? (start >= 0 && !rubyCellOf(segment)
      ? state.strAdvance({ ...segment, text: ' ', ...slicedTextMetadata(segment, start, start + 1) }, ' ')
      : 0);
    const leadingGapPx = leadingAutoSpacePx(state, segment);
    return {
      text: segment.metricOnly ? '' : rubyCellOf(segment) ? undefined : segment.text,
      widthPx: segment.measuredWidth, spacePx,
      ...(spaceWidths ? { spaceWidths } : {}),
      ...(ideographicSpaceWidths ? { ideographicSpaceWidths } : {}),
      ...(leadingGapPx > 0 ? { leadingGapPx } : {}),
      ...(segment.widthBalanceSpaceSequence ? { balancedSpacePx: balancedSpacePx(Math.max(0, start)) } : {}),
      ...(segmentsHaveRtl([segment]) ? { rtl: true } : {}),
    };
  }
  return { widthPx: segment.measuredWidth, spacePx: 0, ...('isTab' in segment ? { tab: true } : {}) };
}

/** The first `text` of `s` as a segment of its own, measured. */
export function measuredPrefix(state: Pick<PassOperationState, 'strAdvance'>, s: LayoutTextSeg, text: string): LayoutTextSeg {
  return {
    ...s, ...RESET_SLICED_TEXT_MEASUREMENT, text, ...slicedTextMetadata(s, 0, text.length), measuredWidth: state.strAdvance(s, text),
  };
}

/** WORD_JUSTIFIED_INTERWORD_COMPRESSION for a prefix of a breakable (CJK)
 * segment after the line's content: the overflow C the line keeps when the
 * prefix is admitted (0 when it fits naturally), or undefined when refused.
 * The same gap model and factor as a whole unit (fitJustifiedCompression). */
export function justifiedPrefixCompression(state: Pick<PassOperationState,
  'justifiedCompression' | 'justifiedCompressionAdmissionOnly' | 'lineEndIdeographicSpaceHangs' | 'baseRtl' | 'widthPolicy' | 'characterGrid' | 'breakerState'
  | 'strAdvance' | 'availW' | 'scale'>, s: LayoutTextSeg, prefix: string): number | undefined {
  const { breakerState: breaker } = state;
  if (!justifiedCompressionApplies(state) || s.fitTextRegionIndex !== undefined
    || breaker.currentLine.length === 0 || prefix.length === 0) return undefined;
  if (!breaker.justifiedGapModel || breaker.justifiedGapModel.segmentCount !== breaker.currentLine.length) {
    breaker.justifiedGapModel = lineGapModel(breaker.currentLine.map(item => gapSegment(state, item)), undefined, false);
  }
  const previous = breaker.justifiedGapModel;
  const candidate = measuredPrefix(state, s, prefix);
  const model = lineGapModel([gapSegment(state, candidate)], previous, false);
  const overflow = model.visibleWidthPx - state.availW();
  if (!(overflow > 0)) return 0;
  // Admission-only (distribute/lowKashida): CJK content keeps its natural
  // breakable fit, as in fitJustifiedCompression.
  if (state.justifiedCompressionAdmissionOnly === true) return undefined;
  return wordJustifiedInterwordCompressionFactor({
    overflow, naturalGapSum: model.S,
    candidateLineEndSeparator: model.lineEndSeparatorPx,
    previousOpportunitySum: previous.S + previous.lineEndSeparatorPx,
    expansionWithoutCandidate: state.availW() - previous.visibleWidthPx,
  }) === undefined ? undefined : overflow;
}

/** WORD_JUSTIFIED_INTERWORD_COMPRESSION for a unit Word may end a line inside
 * (after a dash): every piece is a candidate of its own, judged against the
 * line that ends with the piece before it. Returns the last piece the line
 * keeps, `overflow` past its end (at most 0: that much room is left), or
 * undefined when every piece is admitted. */
function justifiedPieceEnd(
  state: Pick<PassOperationState, 'baseRtl' | 'widthPolicy' | 'characterGrid' | 'breakerState' | 'strAdvance' | 'availW'
    | 'scale' | 'lineEndIdeographicSpaceHangs' | 'justifiedCompression'>,
  first: LayoutTextSeg, boundaryPx: number, previous: LineGapModel, whole: LineGapModel,
): Readonly<{ end: number; overflow: number }> {
  let before = previous;
  let kept = { end: 0, overflow: 0 };
  for (const end of [...textBreakOffsets(first.explicitBreaks), undefined]) {
    const piece = end === undefined ? undefined : measuredPrefix(state, first, first.text.slice(0, end));
    if (piece) piece.measuredWidth += boundaryPx;
    const model = piece ? lineGapModel([gapSegment(state, piece)], previous, false) : whole;
    const overflow = model.visibleWidthPx - state.availW();
    if (overflow > 0 && wordJustifiedInterwordCompressionFactor({
      overflow, naturalGapSum: model.S,
      candidateLineEndSeparator: model.lineEndSeparatorPx,
      previousOpportunitySum: before.S + before.lineEndSeparatorPx,
      expansionWithoutCandidate: state.availW() - before.visibleWidthPx,
    }) === undefined) return kept;
    kept = { end: end ?? first.text.length, overflow };
    before = model;
  }
  return { end: Number.POSITIVE_INFINITY, overflow: 0 };
}

/** Refuse only when the existing cap cannot possibly admit this singleton.
 * Each supported piece has non-space content and at most one tail U+0020,
 * so every source space-run has length one, even across piece boundaries.
 * The enumerator therefore adds an ordered subset of these same nonnegative
 * widths (an atomic SPACE+mark suppresses w by w-w). Adding extra nonnegative
 * widths in that order is an IEEE-monotone upper bound; a flat sum would NOT
 * bound the differently grouped arithmetic of general consecutive spaces.
 * Natural width and the candidate-only tail use the model's exact fold and
 * subtraction order. No model receipt is needed for this proven refusal. */
function certifiedCapRefusalOverflow(state: Pick<PassOperationState,
  'breakerState' | 'scale' | 'characterGrid' | 'availW'>, first: LayoutTextSeg, markPx: () => number): number | undefined {
  const { breakerState: breaker } = state;
  if (breaker.currentLine.length === 0 || breaker.justifiedGapModel !== undefined
    || breaker.justifiedCompressionPx > 0 || breaker.latinLineGaps.length > 0
    || breaker.mixedSpace.compressed) return undefined;
  let naturalWidth = 0;
  let upperGapSum = 0;
  let candidateTail = 0;
  for (let index = 0; index <= breaker.currentLine.length; index += 1) {
    const segment = index === breaker.currentLine.length ? first : breaker.currentLine[index]!;
    // Width-mutating legacy compression/condensation keeps its original
    // model path; this receipt omission is only for ordinary stable advances.
    if (!('text' in segment) || segment.text.length === 0 || segment.text === ' '
      || segment.metricOnly || rubyCellOf(segment) || segment.verticalRun || segment.tateChuYoko
      || segment.fitTextRegionIndex !== undefined || segment.fitTextPerGapPx !== undefined
      || segment.snapGridClass !== undefined || segment.autoSpaceBeforePt !== undefined
      || segment.autoSpaceLeadingPx !== undefined || segment.autoSpaceCompressible
      || segment.optionalHyphen || segment.optionalHyphenWord || segment.optionalHyphenGlyph
      || segment.optionalHyphenBreaks !== undefined || segment.explicitBreaks !== undefined
      || segment.latinSpaceCompressionEligible || segment.latinSpaceCompressionPx !== undefined
      || segment.latinNaturalTrailingSpacePx !== undefined || segment.mixedSpaceAverageWidthRatio !== undefined
      || segment.mixedNaturalTrailingSpacePx !== undefined || segment.punctuationCompressions !== undefined
      || segment.widthBalanceGridDeltaFactor !== undefined || segment.widthBalanceSpaceSequence
      || segment.widthBalanceSpaceAdjustmentPt !== undefined
      || condensedSpacingMayFloor(segment, state.characterGrid, state.scale)
      || hasCJKBreakOpportunity(segment.text)
      || !Number.isFinite(segment.measuredWidth) || segment.measuredWidth < 0) return undefined;
    const space = segment.text.indexOf(' ');
    if (space >= 0 && space !== segment.text.length - 1) return undefined;
    naturalWidth += segment.measuredWidth;
    if (!Number.isFinite(naturalWidth)) return undefined;
    if (space < 0) continue;
    const clusters = segment.shapedSpaceClusters ?? segment.shapedClusters;
    const cluster = clusters?.[0];
    // Match the existing scalar gap authority, without substituting an
    // isolated-space measurement or the general duplicate-offset Map policy.
    if (clusters?.length !== 1 || cluster?.range.start !== space
      || cluster.range.end !== space + 1 || cluster.advancePt === undefined) return undefined;
    const width = contextualSpaceWidthPx(state, segment, cluster.advancePt);
    if (!Number.isFinite(width) || width < 0) return undefined;
    upperGapSum += width;
    if (!Number.isFinite(upperGapSum)) return undefined;
    if (index === breaker.currentLine.length) candidateTail += width;
  }
  const overflow = (naturalWidth - candidateTail) - state.availW();
  return Number.isFinite(overflow) && overflow > 0
    && wordJustifiedCompressionExceedsCap(overflow, upperGapSum)
    // Nor without the mark that hangs at its end.
    && wordJustifiedCompressionExceedsCap(overflow - markPx(), upperGapSum) ? overflow : undefined;
}

/** Admit the whole unit against the same natural gap model that layout uses
 * for paint. Advances are never shortened here; compression is line-owned. */
export function fitJustifiedCompression(state: Pick<PassOperationState,
  'justifiedCompression' | 'justifiedShares' | 'justifiedCompressionAdmissionOnly' | 'baseRtl' | 'widthPolicy' | 'characterGrid' | 'breakerState'
  | 'segAdvance' | 'strAdvance' | 'availW' | 'textSegmentBox' | 'addToLine' | 'scale' | 'measurement' | 'flush'
  | 'reservePrefixWork' | 'lineFit' | 'kinsoku' | 'overflowPunct' | 'cjkClosingMarkHang' | 'lineEndIdeographicSpaceHangs'>, first: LayoutTextSeg,
  rawFirstBox?: ReturnType<PassOperationState['textSegmentBox']>,
  /** Ends the line before `first`, which leads the unit `pieces`, `width`
   * wide as it fits (its line-end U+0020 left out) and `piecesWidth`
   * measured, both as placed after the line's last item; in place of a
   * plain flush. */
  endLineBefore?: (width: number, pieces: readonly Readonly<{ segment: LayoutTextSeg; text: string }>[], piecesWidth: number) => void,
  /** The advance of the mark that ends the unit `pieces` and may hang, or 0. */
  unitEndMarkPx?: (pieces: readonly Readonly<{ segment: LayoutTextSeg; text: string }>[]) => number,
): boolean {
  if (!justifiedCompressionApplies(state) || first.fitTextRegionIndex !== undefined) return false;
  const { breakerState: breaker } = state;
  if (breaker.justifiedUnitEnd) {
    if (breaker.justifiedUnitEnd === first) breaker.justifiedUnitEnd = undefined;
    return false;
  }
  // East Asian text may end a line at any seam its marks allow. Every piece
  // asks for its own unit, so the lines past the seam are not read for it.
  const endsAtSeam = justifiedSharesApply(state)
    ? (member: LayoutSeg, follower: LayoutSeg) => mayBreakBetween(state, member, follower) : undefined;
  // A word joined from many runs is collected up to WINDOW_LINES of ink: the
  // refusal below holds for the whole word (linear in a word broken over
  // many lines).
  const members = candidateUnit(first, breaker.queue, {
    bound: WINDOW_LINES * state.availW(),
    ink: (segment) => inkAdvance(segment.text, state.segAdvance(segment),
      (end) => state.strAdvance(segment, segment.text.slice(0, end))),
  }, endsAtSeam);
  // Opaque successors stay with their own placement path. Ruby is itself an
  // opaque, measured text unit and participates without opening adjacent gaps.
  if (members.some(member => !('text' in member))) return false;
  // The distribute/lowKashida (admission-only) extension is measured for
  // Latin words only. A unit with an internal CJK break opportunity keeps the
  // ordinary breakable fit (issue #1660 controls: Word wraps the last ideograph
  // of a distributed CJK word instead of compressing the line's spaces).
  // A distributed line with U+0020 follows WORD_MODE15_JUSTIFIED_SHARES.
  if (state.justifiedCompressionAdmissionOnly === true
    && !(justifiedSharesApply(state) && breaker.currentLine.some((item) => 'text' in item && item.text.includes(' ')))
    && members.some(member => 'text' in member && breaksBetweenCharacters(member))) {
    // Record the refused unit as the refusal path below does, so its later
    // members are not collected again (linear in the unit length).
    if (members.length > 1) breaker.justifiedUnitEnd = members.at(-1);
    return false;
  }
  let previousText = breaker.currentLine.at(-1);
  const boundaries: number[] = [];
  const boxes = members.map((member, index) => {
    if (!('text' in member)) throw new Error('A text candidate lost its placement unit');
    // The caller has just acquired this raw box in the same synchronous
    // attempt. Reuse neither a paired width nor a follower's box.
    const reuseFirst = index === 0 && rawFirstBox;
    const box = reuseFirst || state.textSegmentBox(member);
    if (reuseFirst) {
      member.leadingWordBoundaryPx = undefined;
      member.snapGridNaturalWidthPx = box.width;
    }
    // WORD_KERNED_SPACE_PAIRS: the same seam oracle that placement re-resolves.
    const boundary = seamPairAdvance(state,
      previousText && 'text' in previousText ? previousText : undefined, member, box.width);
    boundaries.push(boundary);
    member.measuredWidth = box.width + boundary;
    previousText = member;
    return box;
  });
  // New admission-only paragraphs leave natural acquisition unchanged.
  // Only a real complete-unit attempt needs contextual gap detail. Do not
  // remeasure committed boxes here: their advances already own their seams.
  // Reacquiring the live request avoids a separate receipt/cache lifetime.
  if (state.justifiedCompressionAdmissionOnly === true) {
    for (const group of [breaker.currentLine, members]) {
      for (const segment of group) {
        if ('text' in segment && segment.text.includes(' ') && !rubyCellOf(segment) && !segment.metricOnly
          && segment.textLayoutService && segment.textShapeRequest) {
          segment.shapedSpaceClusters = state.measurement.acquireCompressionSpaceClusters(segment);
        }
      }
    }
  }
  const markPx = (): number =>
    unitEndMarkPx?.((members as LayoutTextSeg[]).map((segment) => ({ segment, text: segment.text }))) ?? 0;
  // Keep the default/full-plan path unchanged. A certified cap failure omits
  // only an unused lazy prefix cache and still takes the common refusal path.
  // Later fits rebuild when absent; accepted final contraction rebuilds fresh,
  // while the admission-only C0 finalizer consumes no such cache.
  const refusedOverflow = state.justifiedCompressionAdmissionOnly === true && members.length === 1
    ? certifiedCapRefusalOverflow(state, first, markPx) : undefined;
  let overflow = refusedOverflow ?? 0;
  let factor: number | undefined;
  let kept: ReturnType<typeof justifiedPieceEnd> | undefined;
  const next = breaker.queue.at(members.length - 1);
  const gapAfterPx = next && 'text' in next && isCjkBreakChar(next.text.codePointAt(0) ?? 0)
    ? leadingAutoSpacePx(state, next) : 0;
  const shares = refusedOverflow === undefined ? justifiedShares(state, members, gapAfterPx) : undefined;
  if (shares !== undefined) {
    overflow = shares.overflowPx;
    factor = shares.admitted ? 0 : undefined;
  } else if (refusedOverflow === undefined) {
    if (!breaker.justifiedGapModel || breaker.justifiedGapModel.segmentCount !== breaker.currentLine.length) {
      breaker.justifiedGapModel = lineGapModel(breaker.currentLine.map(s => gapSegment(state, s)), undefined, false);
    }
    const previous = breaker.justifiedGapModel;
    const model = lineGapModel(members.map(s => gapSegment(state, s)), previous, false);
    overflow = model.visibleWidthPx - state.availW();
    const compressionFor = (overflowPx: number): number | undefined => wordJustifiedInterwordCompressionFactor({
      overflow: overflowPx, naturalGapSum: model.S,
      candidateLineEndSeparator: model.lineEndSeparatorPx,
      previousOpportunitySum: previous.S + previous.lineEndSeparatorPx,
      expansionWithoutCandidate: state.availW() - previous.visibleWidthPx,
    });
    factor = overflow > 0 ? compressionFor(overflow) : 0;
    if (overflow > 0 && first.explicitBreaks !== undefined && breaker.currentLine.length > 0
      && state.justifiedCompressionAdmissionOnly !== true) {
      kept = justifiedPieceEnd(state, first, boundaries[0]!, previous, model);
      if (kept.end !== Number.POSITIVE_INFINITY) factor = undefined;
    }
    if (factor === undefined && !(kept && kept.end !== Number.POSITIVE_INFINITY) && breaker.currentLine.length > 0) {
      // The mark that ends the unit hangs where the gaps cannot take it too.
      const insidePx = overflow - markPx();
      if (insidePx > 0 && insidePx < overflow) {
        factor = compressionFor(insidePx);
        if (factor !== undefined) overflow = insidePx;
      }
    }
  }
  if (factor === undefined) {
    for (const [index, member] of members.entries()) member.measuredWidth = boxes[index].width;
    if (kept && kept.end > 0 && kept.overflow > 0) {
      const { end } = kept;
      const head = measuredPrefix(state, first, first.text.slice(0, end));
      const box = state.textSegmentBox(head);
      head.leadingWordBoundaryPx = boundaries[0];
      head.measuredWidth = box.width + boundaries[0]!;
      breaker.queue.unshift({ ...first, ...RESET_SLICED_TEXT_MEASUREMENT, text: first.text.slice(end), measuredWidth: 0,
        joinPrev: undefined, hardJoinPrev: undefined, ...slicedTextMetadata(first, end, first.text.length),
        src: first.src ? { ...first.src, charOffset: first.src.charOffset + end } : undefined });
      state.addToLine(head, head.measuredWidth, box.height, box.ascent, box.descent);
      breaker.justifiedCompressionPx = kept.overflow;
      state.flush(undefined, false, breaker.queue.peek()?.src);
      return true;
    }
    // An adjusted candidate that was refused must be reconsidered at a fresh
    // line origin; the ordinary isolated-width path cannot override this fit.
    if (boundaries.some(delta => delta !== 0) && breaker.currentLine.length > 0) {
      if (endLineBefore) {
        // The unit as placed where it stands, every member with its pair
        // (the first one's predecessor moves down with a retracted end),
        // and no compression: that is this admission's own.
        const textMembers = members as LayoutTextSeg[];
        const piecesWidth = boxes.reduce((sum, box, index) => sum + box.width + boundaries[index]!, 0);
        const last = textMembers.at(-1)!;
        const trimmed = last.text.replace(/ +$/u, '');
        const trailing = trimmed.length < last.text.length && !lineEndSpaceCharged(state)
          ? boxes.at(-1)!.width - state.strAdvance(last, trimmed) : 0;
        endLineBefore(piecesWidth - trailing, textMembers.map((segment) => ({ segment, text: segment.text })), piecesWidth);
        return true;
      }
      state.flush(undefined, false, first.src);
      breaker.queue.unshift(first);
      return true;
    }
    if (members.length > 1) breaker.justifiedUnitEnd = members.at(-1);
    return false;
  }
  for (const [index, member] of members.entries()) {
    if (member !== first) breaker.queue.shift();
    if (!('text' in member)) throw new Error('A text candidate lost its placement unit');
    const box = boxes[index];
    member.leadingWordBoundaryPx = boundaries[index];
    state.addToLine(member, member.measuredWidth, box.height, box.ascent, box.descent);
  }
  breaker.justifiedCompressionPx = Math.max(0, overflow);
  return true;
}

export type SeamPairState = Pick<PassOperationState,
  'measurement' | 'widthPolicy' | 'characterGrid' | 'scale' | 'reservePrefixWork'>;

/** WORD_KERNED_SPACE_PAIRS: the font's pair adjustment across the seam
 * between `previous` and `s`, which follows it on the same line, when one side
 * of the seam is U+0020 (the separator ending a word piece, or a space split
 * from its glyph by a font slot). A piece already measures the pairs inside
 * it; only the seam pair is missing from the isolated measurements. The seam
 * oracle acquires it from the selected face (never a constant) and declines
 * unless both pieces belong to one identically formatted source sequence with
 * kerning applying. Snapped-grid cells keep their own allocation.
 *
 * The pair adjusts the advance of the seam's first character (the space, or
 * the glyph before a slot-split space). Under
 * WORD_CONDENSED_SPACING_ADVANCE_FLOOR that character's committed contextual
 * advance (the last floor unit of `previous`) is floored at zero with the pair
 * folded in, so only the floored difference is charged; the charge
 * never exceeds `widthPx`, the following piece's own advance, so no piece
 * takes a negative width. Intrinsic sizing keeps its registered-unit
 * acquisition (joined physical units) unchanged. */
export function seamPairAdvance(
  state: SeamPairState,
  previous: LayoutSeg | undefined,
  s: LayoutTextSeg,
  widthPx: number,
): number {
  if (!previous || !('text' in previous)) return 0;
  if (state.widthPolicy === 'intrinsic' && (previous.semanticSlotSpans || s.semanticSlotSpans)) {
    return state.measurement.wordBoundaryAdvance(previous, s);
  }
  // Cheap declines first: the seam oracle pairs only kerned text with
  // exactly one side of the seam a U+0020, and returns no pair otherwise.
  if (previous.textShapeRequest?.kerning !== true || !previous.text || !s.text
    || previous.text.endsWith(' ') === s.text.startsWith(' ')) return 0;
  const { characterGrid, scale } = state;
  if (snapToCharsClass(s, characterGrid) || snapToCharsClass(previous, characterGrid)) return 0;
  let pair = state.measurement.kernedSpaceSeamAdvance(previous, s);
  if (pair === 0) return 0;
  if (condensedSpacingMayFloor(previous, characterGrid, scale)) {
    // The committed contextual advance of the seam's first character (its
    // pairs inside `previous` included), exactly as segAdvanceWidth floors it.
    const units = state.measurement.condensedAdvanceUnits(
      previous, previous.text, 0, characterGrid, state.reservePrefixWork);
    const last = units ? condensedUnitAdvancesPx(previous, characterGrid, scale, units).at(-1) : undefined;
    if (last !== undefined) pair = Math.max(0, last + pair) - Math.max(0, last);
  }
  return Math.max(pair, -Math.max(0, widthPx));
}

/** {@link seamPairAdvance} against the text piece ending the current line;
 * a piece starting a line takes none. */
export function kernedSpacePairAdvance(
  state: SeamPairState & Pick<PassOperationState, 'breakerState'>,
  s: LayoutTextSeg,
  widthPx: number,
): number {
  return seamPairAdvance(state, state.breakerState.currentLine.at(-1), s, widthPx);
}

export function performTextSegmentBox(
  operationState: PassOperationState,
  s: LayoutTextSeg,
): Readonly<{
  width: number;
  height: number;
  ascent: number;
  descent: number;
}> {
  const {
    measurement,
    effectiveFontPx,
    measureText,
    verticalInkExtra,
    ctx,
    scale,
    fontFamilyClasses,
    characterGrid,
  } = operationState;

  s.leadingWordBoundaryPx = undefined;
  // Fitting needs the spaces' contextual advances, not every prefix of a
  // possibly overlong word. Full cluster acquisition belongs to final slices.
  const measured = justifiedCompressionApplies(operationState) && s.text.includes(' ') && !rubyCellOf(s)
    && (!operationState.justifiedCompressionAdmissionOnly || s.metricOnly)
    ? measurement.measureSegment(s, 'spaces')
    : measureText(s, snapToCharsClass(s, characterGrid) === 'eastAsia');
  let width = segAdvanceWidth(
    s,
    measured.width + verticalInkExtra(s, s.text),
    characterGrid,
    scale,
    condensedNaturalClusters(operationState, s, s.text),
  ) + leadingAutoSpacePx(operationState, s);
  // WORD_RUBY_ALIGN_PLACEMENT: the run's one cell geometry; a piece advances
  // by its share of the widening to a longer guide.
  const rubyCell = s.rubyGroup ? performRubyCell(operationState, s) : undefined;
  width += rubyCell ? rubyPieceWideningPx(s, rubyCell) : 0;
  s.snapGridNaturalWidthPx = width;
  // The seam pair with the preceding piece (WORD_KERNED_SPACE_PAIRS; for
  // max-content also the separator pair of registered physical units, whose
  // ordinary text the intrinsic merge already joins) is resolved by the
  // caller against the actual predecessor: see kernedSpacePairAdvance.

  const fullPx = s.fontSize * scale;
  let metricMeasurement = measured;
  let metricEmPx = effectiveFontPx(s);
  if (s.metricOnly && s.metricProbeText) {
    // Reserved-separator participant: its own text is
    // empty, so its vertical metrics come from its bounded probe through the
    // same selected face, at the existing effective metric size in this
    // caller's scale (super/sub scaling; small caps keep the full-size policy
    // of the branch below). Width stays the empty measurement above; probe
    // clusters, ink and advance are never retained. Position applies once below.
    const probeEmPx = lineCountsFullSize(s) ? fullPx : metricEmPx;
    const probe = s.textLayoutService && s.textShapeRequest
      ? s.textLayoutService.shape({
          ...independentTextShapeRequest(s.textShapeRequest, s.metricProbeText),
          fontSizePt: probeEmPx,
          measure: true,
          clusterGeometry: false,
        })
      : undefined;
    const fallback = probe ? undefined : measurement.measureWithFont(
      buildFont(s.bold, s.italic, probeEmPx, s.fontFamily, fontFamilyClasses, s.fontRoute),
      s.metricProbeText,
    );
    metricMeasurement = {
      width: measured.width,
      actualBoundingBoxAscent: probe ? probe.ascentPt : fallback!.actualBoundingBoxAscent,
      actualBoundingBoxDescent: probe ? probe.descentPt : fallback!.actualBoundingBoxDescent,
      fontBoundingBoxAscent: probe ? probe.ascentPt : fallback!.fontBoundingBoxAscent,
      fontBoundingBoxDescent: probe ? probe.descentPt : fallback!.fontBoundingBoxDescent,
    } as TextMetrics;
    metricEmPx = probeEmPx;
  } else if (lineCountsFullSize(s) && metricEmPx !== fullPx) {
    if (s.textLayoutService && s.textShapeRequest) {
      const shaped = s.textLayoutService.shape({
        ...(s.text ? s.textShapeRequest : independentTextShapeRequest(s.textShapeRequest, 'X')),
        fontSizePt: fullPx,
        measure: true,
        clusterGeometry: false,
      });
      metricMeasurement = {
        width: shaped.advancePt,
        actualBoundingBoxAscent: shaped.ascentPt,
        actualBoundingBoxDescent: shaped.descentPt,
        fontBoundingBoxAscent: shaped.ascentPt,
        fontBoundingBoxDescent: shaped.descentPt,
      } as TextMetrics;
    } else {
      metricMeasurement = measurement.measureWithFont(
        buildFont(s.bold, s.italic, fullPx, s.fontFamily, fontFamilyClasses, s.fontRoute),
        s.text || 'X',
      );
    }
    metricEmPx = fullPx;
  }

  const corrected = measuredLineMetrics(metricMeasurement, fullPx);
  // Selected resource sides come from the same admitted face as the line
  // height; native reference sides are policy geometry only. Ruby composes an
  // additional box outside either simple OpenType projection, so retain
  // measured sides for it.
  // A ruby base with an authored hpsRaise keeps its own design sides: the
  // guide only raises the ascent (WORD_RUBY_LINE_ASCENT below). Ruby without
  // hpsRaise is outside that measured class and keeps measured sides.
  const designOwnsSides =
    rubyKeepsDesignBox(s) &&
    s.resolvedResourceVerticalMetric &&
    s.resolvedDesignAscentRatio != null &&
    s.resolvedDesignDescentRatio != null;
  let ascent = designOwnsSides ? s.resolvedDesignAscentRatio! * metricEmPx : corrected.ascent;
  let descent = designOwnsSides ? s.resolvedDesignDescentRatio! * metricEmPx : corrected.descent;
  // The base's own font box, before w:position and vertAlign move it
  // (a rightVertical column is centred on it, wherever it is moved).
  const baseBoxAscentPx = ascent;
  const baseBoxDescentPx = descent;
  // WORD_VERTICAL_LINE_CENTRED_BOX: across an upright vertical line the run's
  // box is centred on the axis the glyphs paint on, one vertical single line
  // high (the horizontal box plus the measured addition).
  // A positioned vertical run keeps its face's design box (it moves whole).
  const verticalLineRun = s.verticalRun === true || s.tateChuYoko === true
    || s.verticalFrameRun === 'upright';
  const verticalDesignBox = verticalLineRun
    && s.resolvedResourceVerticalMetric
    && s.resolvedDesignAscentRatio != null && s.resolvedDesignDescentRatio != null
    && rubyKeepsDesignBox(s)
    ? (s.resolvedDesignAscentRatio + s.resolvedDesignDescentRatio) * metricEmPx
    : ascent + descent;
  const verticalSingle = verticalLineRun
    ? wordVerticalSingleLinePx(verticalDesignBox, metricEmPx, verticalFarEastClass(s), scale)
    : 0;
  if (verticalLineRun) {
    ascent = verticalSingle / 2;
    descent = verticalSingle / 2;
    // WORD_VERTICAL_LINE_CENTRED_BOX: w:position (§17.3.2.24) moves the whole
    // centred box across the line (a line positioned uniformly is restored
    // to its axis when it closes).
    const positionPx = s.positionExtendsLineBox === false ? 0 : (s.position ?? 0) * scale;
    ascent += positionPx;
    descent -= positionPx;
  } else {
    if (s.verticalFrameRun === 'rotated') {
      // WORD_VERTICAL_LINE_CENTRED_BOX: a quarter-turned frame keeps the
      // horizontal partition and adds the vertical single-line addition
      // equally to both sides.
      const extraPx = wordVerticalSingleLinePx(ascent + descent, metricEmPx, verticalFarEastClass(s), scale)
        - (ascent + descent);
      ascent += extraPx / 2;
      descent += extraPx / 2;
    }
    if (positionMovesLineBox(s)) {
      // WORD_POSITIONED_RUN_LINE_BOX: the whole box moves (§17.3.2.24).
      const positionPx = (s.position ?? 0) * scale;
      ascent += positionPx;
      descent -= positionPx;
    }
  }
  if (s.ruby && rubyCell && (!s.textBoxLineFloor || s.textBoxVertical)) {
    void WORD_RUBY_LINE_ASCENT;
    // WORD_RUBY_LINE_ASCENT: with an authored hpsRaise the guide's em box
    // stands that far above the base baseline, and the line's ascent is the
    // larger of the base ascent and the guide's top. Without hpsRaise the
    // retained ink-derived reserve keeps its established additive form.
    // In a vertical line the guide is centred on its axis and reserves half
    // of its own vertical single line toward the head
    // (WORD_VERTICAL_RUBY_UPRIGHT_GUIDE). The guide stands on its own base,
    // which w:position moves (§17.3.2.24).
    const basePositionPx = verticalLineRun && s.positionExtendsLineBox !== false
      ? (s.position ?? 0) * scale : 0;
    if (rubyCell.column) {
      // WORD_RUBY_ALIGN_PLACEMENT: a rightVertical column is centred across
      // the line on the base's font box and extends the line as far as it
      // reaches above and below it; hpsRaise does not move it.
      const halfPx = rubyCell.column.lengthPx / 2;
      // The base moves by w:position and vertAlign, and the column with it
      // (retainedBaselineOffsetPt). A line's uniform position is restored
      // when it closes, so the displacement paint applies lies between the
      // vertAlign shift alone and with the whole authored position: the line
      // holds the column at either extreme.
      const alignPx = wordRunVerticalAlignRaisePt(s.vertAlign, s.fontSize) * scale;
      const fullPx = alignPx + (s.position ?? 0) * scale;
      const centrePx = (baseBoxAscentPx - baseBoxDescentPx) / 2;
      ascent = Math.max(ascent, centrePx + halfPx + Math.max(alignPx, fullPx));
      descent = Math.max(descent, halfPx - centrePx - Math.min(alignPx, fullPx));
    } else {
      ascent = s.ruby.hpsRaisePt != null
        ? Math.max(ascent, basePositionPx + rubyCell.raisePx + rubyCell.headPx)
        : ascent + rubyCell.raisePx;
    }
  }
  return { width, height: s.fontSize, ascent, descent };
}

/** WORD_VERTICAL_LINE_CENTRED_BOX: the run's face is of Word's Far East
 * single-line class. Without admitted face data, East Asian text takes the
 * Far East fallback class its single line already uses. */
function verticalFarEastClass(s: LayoutTextSeg): boolean {
  if (s.resolvedFarEastLineClass) return true;
  if (s.resolvedLineHeightRatio != null) return false;
  return s.metricEastAsian === true || EAST_ASIAN_RE.test(s.text);
}

export function performAppendQueuedIdeographicSpaceSegment(
  operationState: PassOperationState,
  source: LayoutTextSeg,
): void {
  const { breakerState, addToLine, textSegmentBox } = operationState;

  if (
    !operationState.lineEndIdeographicSpaceHangs ||
    /\s$/u.test(source.text) ||
    rubyCellOf(source) !== undefined ||
    source.tateChuYoko === true ||
    source.fitTextRegionIndex !== undefined
  )
    return;
  const follower = breakerState.queue.peek();
  if (
    !follower ||
    !('text' in follower) ||
    follower.joinPrev !== true ||
    follower.text.length === 0 ||
    [...follower.text].some((character) => character !== '\u3000')
  )
    return;
  breakerState.queue.shift();
  const followerBox = textSegmentBox(follower);
  follower.measuredWidth = followerBox.width;
  addToLine(follower, followerBox.width, followerBox.height, followerBox.ascent, followerBox.descent);
}

/** The box of an equation (WORD_EQUATION_LINE_BOX). */
export function performMeasureMath(
  { scale, setMeasureFont, fontFamilyClasses, measurement }: PassOperationState,
  seg: LayoutMathSeg,
  availablePx = Infinity,
): Readonly<{ width: number; ascent: number; descent: number }> {
  const emPx = seg.fontSize * scale;
  const render = seg.mathMetadata;
  let leading = 0;
  if (!render || render.available === false) {
    setMeasureFont(buildFont(false, false, emPx, null, fontFamilyClasses));
    const m = measurement.measureCurrentText(seg.fallbackText);
    seg.measuredWidth = m.width;
    seg.mathAscent = m.fontBoundingBoxAscent ?? m.actualBoundingBoxAscent ?? emPx * SYNTHETIC_ASCENT_EM;
    seg.mathDescent = m.fontBoundingBoxDescent ?? m.actualBoundingBoxDescent ?? emPx * SYNTHETIC_DESCENT_EM;
  } else {
    let drawn = render;
    while (drawn.broken && !fitsLineWidth(drawn.widthEm * emPx, availablePx)) drawn = drawn.broken;
    seg.mathResourceKey = drawn.resourceKey;
    // Ink extents (from the MathJax SVG viewBox) position the rasterized
    // glyph relative to the baseline when drawing.
    seg.measuredWidth = drawn.widthEm * emPx;
    seg.mathAscent = drawn.ascentEm * emPx;
    seg.mathDescent = drawn.descentEm * emPx;
    leading = emPx * MATH_LEADING_EM;
  }
  // The LINE BOX must reserve at least a normal single line for the
  // run's font size. A short equation — e.g. a lone "−" — has near-zero ink
  // height; using that as the line height would collapse the line (and the
  // table row) and pin the glyph to the very top of the cell. Floor to the
  // font's natural ascent/descent so math occupies a full line like text
  // does (tall math — fractions, big operators — keeps its larger ink box).
  return {
    width: seg.measuredWidth,
    ascent: Math.max(seg.mathAscent + leading, emPx * SYNTHETIC_ASCENT_EM),
    descent: Math.max(seg.mathDescent, emPx * SYNTHETIC_DESCENT_EM),
  };
}

export function performTabFollowWidth(operationState: PassOperationState, q: LayoutSeg): number {
  const { segAdvance, scale } = operationState;

  if ('isTab' in q) return q.measuredWidth || 0;
  if ('imagePath' in q) return q.widthPt * scale;
  if ('math' in q) return operationState.measureMath(q).width;
  if ('lineBreak' in q) return 0;
  return segAdvance(q);
}

// `word-decimal-tab-separator-resolution`
export function performDecimalAlignmentPoint(
  segments: readonly LayoutSeg[],
): Readonly<{ segmentIndex: number; charOffset: number }> | null {
  for (let segmentIndex = 0; segmentIndex < segments.length; segmentIndex += 1) {
    const segment = segments[segmentIndex]!;
    if (!('text' in segment)) continue;
    const separator = segment.text.indexOf('.');
    if (separator >= 0) return { segmentIndex, charOffset: separator };
  }

  let lastDigit: Readonly<{ segmentIndex: number; charOffset: number }> | null = null;
  let inFirstNumber = false;
  for (let segmentIndex = 0; segmentIndex < segments.length; segmentIndex += 1) {
    const segment = segments[segmentIndex]!;
    if (!('text' in segment)) {
      if (inFirstNumber) return lastDigit;
      continue;
    }
    let charOffset = 0;
    for (const scalar of segment.text) {
      charOffset += scalar.length;
      if (/\p{Decimal_Number}/u.test(scalar)) {
        inFirstNumber = true;
        lastDigit = { segmentIndex, charOffset };
      } else if (inFirstNumber) {
        return lastDigit;
      }
    }
  }
  return lastDigit;
}

export function performDecimalAlignmentPrefixWidth(
  operationState: PassOperationState,
  segments: readonly LayoutSeg[],
): number | undefined {
  const { strAdvance, tabFollowWidth, decimalAlignmentPoint } = operationState;

  const point = decimalAlignmentPoint(segments);
  if (!point) return undefined;
  let width = 0;
  for (let index = 0; index < point.segmentIndex; index += 1) {
    width += tabFollowSeamWidth(operationState, segments, index);
  }
  const segment = segments[point.segmentIndex]!;
  if (!('text' in segment)) return width;
  const prefixWidth = strAdvance(segment, segment.text.slice(0, point.charOffset));
  // The separator follows the segment's seam pair, which precedes its glyphs.
  return width + prefixWidth + seamPairAdvance(operationState, segments[point.segmentIndex - 1],
    segment, tabFollowWidth(segment));
}

/** Advance of `segments[index]` in a tab's following cell, with the
 * WORD_KERNED_SPACE_PAIRS seam pair against its predecessor in that cell, so
 * right/center/decimal and positional alignment use the widths that placement
 * commits. The cell's first item follows the tab, which takes no pair. */
function tabFollowSeamWidth(
  operationState: PassOperationState,
  segments: readonly LayoutSeg[],
  index: number,
): number {
  const segment = segments[index]!;
  const width = operationState.tabFollowWidth(segment);
  return 'text' in segment
    ? width + seamPairAdvance(operationState, segments[index - 1], segment, width)
    : width;
}

export function performTabFollowingMetrics(operationState: PassOperationState, physicalDecimalTab?: LayoutTabSeg): Readonly<{
  totalWidth: number;
  /** The spaces at the end of the cell, part of `totalWidth`. */
  trailingSpaceWidth: number;
  decimalPrefixWidth?: number;
  physicalDecimalOffset?: number;
}> {
  const { breakerState, decimalAlignmentPrefixWidth } = operationState;

  const following: LayoutSeg[] = [];
  let totalWidth = 0;
  const advances = physicalDecimalTab ? [] as number[] : undefined;
  for (const q of breakerState.queue) {
    if ('isTab' in q || 'lineBreak' in q) break;
    following.push(q);
    const width = tabFollowSeamWidth(operationState, following, following.length - 1);
    totalWidth += width;
    advances?.push(width);
  }
  const trailingSpaceWidth = trailingSpaceSuffixWidth(following, operationState);
  const decimalPrefixWidth = decimalAlignmentPrefixWidth(following);
  if (decimalPrefixWidth === undefined) return { totalWidth, trailingSpaceWidth };
  if (!advances) return { totalWidth, trailingSpaceWidth, decimalPrefixWidth };
  const point = operationState.decimalAlignmentPoint(following);
  if (!point) return { totalWidth, trailingSpaceWidth, decimalPrefixWidth };
  const selected = following[point.segmentIndex]!;
  if (!('text' in selected) || selected.text[point.charOffset] !== '.') {
    return { totalWidth, trailingSpaceWidth, decimalPrefixWidth };
  }
  // Keep the selected prefix's acquisition arithmetic: subtracting earlier
  // widths from the whole logical prefix can lose a short caret's precision.
  const selectedPrefixAdvance = operationState.strAdvance(
    selected, selected.text.slice(0, point.charOffset),
  ) + seamPairAdvance(operationState, following[point.segmentIndex - 1],
    selected, operationState.tabFollowWidth(selected));
  // Existing fit-back owns a hypothetical unwrapped line through this entire
  // terminal cell. Include the committed prefix and actual tab in host UAX
  // context; this is not the shorter actual line's alignment point. Retain the
  // result once when the tab is admitted, not on each following word/line.
  const prefix = breakerState.currentLine;
  const cellStart = prefix.length + 1;
  const segments = [...prefix, physicalDecimalTab!, ...following];
  const physicalDecimalOffset = physicalDecimalAlignmentPoint({
    segments, point: { ...point, segmentIndex: cellStart + point.segmentIndex },
    cellStart, cellEnd: segments.length,
    resolveOrder: operationState.passContext.decimalOrder,
    advances: [...prefix.map(segment => segment.measuredWidth), 0, ...advances],
    selectedPrefixAdvance,
    model: tabLineOrderModel(operationState.bidiOrdering),
  });
  return { totalWidth, trailingSpaceWidth, decimalPrefixWidth, ...(physicalDecimalOffset === undefined ? {} : { physicalDecimalOffset }) };
}

/** Bracket close to the line band; probing a whole suffix midpoint on
 * every queued line repeats long measurements for dense sparse breaks. */
function lastFittingMonotoneIndex(count: number, fits: (index: number) => boolean): number {
  if (!count || !fits(0)) return -1;
  let lower = 0, upper = 1;
  while (upper < count && fits(upper)) {
    lower = upper;
    upper = upper * 2 + 1;
  }
  upper = Math.min(upper, count);
  while (lower + 1 < upper) {
    const middle = Math.floor((lower + upper) / 2);
    if (fits(middle)) lower = middle;
    else upper = middle;
  }
  return lower;
}

/** Every protected range of `segment` holds a glue character or a space
 * (WORD_GLUE_CHARACTER_NO_BREAK), none an authored noBreakHyphen glyph. */
function glueProtectedOnly(segment: LayoutTextSeg): boolean {
  return segment.noBreakRanges?.every((range) => {
    const code = segment.text.charCodeAt(range.start);
    return code === 0x20 || isWordGlueCodeUnit(code);
  }) ?? false;
}

export function performEmergencyTextSplit(
  operationState: PassOperationState,
  segment: LayoutTextSeg,
  available: number,
  forceAtLeastOne = true,
): number {
  const {
    prospectiveSnapAdvance,
    measurement,
    effectiveFontPx,
    setMeasureFont,
    strNaturalAdvance,
    strAdvance,
    ctx,
    scale,
    fontFamilyClasses,
    characterGrid,
    verticalGlyphMeasurement,
  } = operationState;

  // A note reference mark is one character to Word: placed whole or not at all.
  if (segment.noteMark === true) {
    operationState.reservePrefixWork(segment.text.length);
    return forceAtLeastOne || strAdvance(segment, segment.text) <= available + LINE_FIT_EPSILON_PX ? segment.text.length : 0;
  }
  let protectedOffsets = protectedNoBreakOffsets(segment);
  // The search reads a window from the text's start and widens it only while
  // the whole window fits, so a word broken over many lines is read about
  // once per line rather than whole on every line.
  const splitWithin = (text: string, truncated: boolean): Readonly<{ split: number; lastLegal: number; fitted: boolean }> => {
    operationState.reservePrefixWork(text.length);
    const graphemeOffsets = [...new Set([0, ...graphemeClusterOffsets(text), text.length])]
      // A window's end may cut a cluster: only the whole text's end is legal there.
      .filter((offset) => !truncated || offset < text.length);
    const lastLegal = graphemeOffsets.filter((offset) => offset > 0 && !protectedOffsets.has(offset)).at(-1) ?? 0;
    let split = 0;
    if (available > 0) {
      const monotoneAllocation =
        charSpacingDeltaPx(segment, scale) >= 0 &&
        snapToCharsClass(segment, characterGrid) !== 'latin';
      if (monotoneAllocation) {
        setMeasureFont(
          buildFont(
            segment.bold,
            segment.italic,
            effectiveFontPx(segment),
            segment.fontFamily,
            fontFamilyClasses,
            segment.fontRoute,
          ),
        );
        measurement.withSegmentKerning(segment, () => {
          const fitted = fitCJKPrefix(
            ctx,
            text,
            available,
            segmentCharacterGridDeltaPx(segment, characterGrid, scale),
            charScaleFactor(segment),
            charSpacingDeltaPx(segment, scale),
            segment.verticalRun === true,
            verticalGlyphMeasurement,
            (prefix) => {
              operationState.reservePrefixWork(prefix.length);
              return strAdvance(segment, prefix);
            },
            operationState.lineEndIdeographicSpaceHangs,
          ).length;
          split =
            graphemeOffsets
              .filter((offset) => offset <= fitted && !protectedOffsets.has(offset))
              .at(-1) ?? 0;
        });
      } else if (canBisectPrefixFit(segment, characterGrid, scale)) {
        // A Latin block's ceil((activeNatural + prefixNatural) / pitch) * pitch
        // minus its fixed allocation is monotone in the retained natural width;
        // a floored negative pitch is bisected too (canBisectPrefixFit). Use that
        // exact active-block allocator, rather than standalone rounding.
        const legal = graphemeOffsets.filter(offset => offset > 0 && !protectedOffsets.has(offset));
        const index = lastFittingMonotoneIndex(legal.length, i => {
          operationState.reservePrefixWork(legal[i]!);
          const natural = strNaturalAdvance(segment, text.slice(0, legal[i]!));
          return fitsLineWidth(prospectiveSnapAdvance(segment, natural), available);
        });
        if (index >= 0) split = legal[index]!;
      } else {
        // Signed spacing outside the advance floor (a negative fitText gap)
        // can make prefix advances non-monotone. Evaluate every legal retained
        // candidate against the exact prospective line block rather than
        // binary-searching a standalone approximation.
        for (const offset of graphemeOffsets) {
          if (offset <= 0 || protectedOffsets.has(offset)) continue;
          operationState.reservePrefixWork(offset);
          const natural = strNaturalAdvance(segment, text.slice(0, offset));
          if (fitsLineWidth(prospectiveSnapAdvance(segment, natural), available)) split = offset;
        }
      }
    }
    const fitted = split > 0;
    if (split <= 0 && forceAtLeastOne) {
      split =
        graphemeOffsets.find((offset) => offset > 0 && !protectedOffsets.has(offset)) ??
        text.length;
    }
    return { split, lastLegal, fitted };
  };
  // Signed spacing outside the advance floor can make prefix advances
  // non-monotone (the exhaustive branch above): it reads the whole text.
  const exhaustive = !(charSpacingDeltaPx(segment, scale) >= 0 && snapToCharsClass(segment, characterGrid) !== 'latin')
    && !canBisectPrefixFit(segment, characterGrid, scale);
  let windowLength = exhaustive ? segment.text.length : Math.min(segment.text.length, 256);
  let result = splitWithin(segment.text.slice(0, windowLength), windowLength < segment.text.length);
  // Widen while the whole window fits, and while it holds no legal offset at
  // all (a forced grapheme may not end at a window cut).
  while (windowLength < segment.text.length
    && (result.lastLegal === 0 || result.split >= result.lastLegal && available > 0)) {
    windowLength = Math.min(segment.text.length, windowLength * 4);
    result = splitWithin(segment.text.slice(0, windowLength), windowLength < segment.text.length);
  }
  // Text leading its line with no fitting boundary that glue characters
  // leave open (WORD_GLUE_CHARACTER_NO_BREAK: a long stretch of them and the
  // spaces beside them) is broken between graphemes rather than overflowing.
  // An authored noBreakHyphen keeps its unit whole past the band.
  if ((result.lastLegal === 0 || !result.fitted) && protectedOffsets.size > 0 && !operationState.breakerState.lineHasInk
    && glueProtectedOnly(segment)) {
    protectedOffsets = new Set();
    result = splitWithin(segment.text, false);
    // U+0020 hangs past a line end (unless lineEndSpaceCharged): the line
    // ends after a protected space run when the text before the run fits.
    // Prefixes only grow, so the scan stops at the first run whose text does
    // not fit.
    const text = segment.text;
    if (!lineEndSpaceCharged(operationState)) for (const match of text.slice(result.split).matchAll(/ +(?=[^ ])/gu)) {
      const before = result.split + match.index;
      if (before === 0) continue;
      operationState.reservePrefixWork(before);
      const natural = strNaturalAdvance(segment, text.slice(0, before));
      if (!fitsLineWidth(prospectiveSnapAdvance(segment, natural), available)) break;
      result = { ...result, split: before + match[0].length };
    }
  }
  let split = result.split;
  // Preserve the existing JLReq/Word line-end hanging rule after switching
  // the emergency splitter from code-point indexes to UTF-16 grapheme offsets.
  while (operationState.lineEndIdeographicSpaceHangs && segment.text.startsWith('\u3000', split)) split += 1;
  return split;
}

/** The last legal break inside `segment` that fits `available`: a SEA break of
 * text that holds them (a member hard-joined to the line reaches here; the
 * offsets leave out protected edges, prepareBreakQueue), otherwise an authored
 * hyphen or URL break. 0 when none fits. */
export function performExplicitTextSplit(
  operationState: PassOperationState,
  segment: LayoutTextSeg,
  available: number,
): number {
  const { prospectiveSnapAdvance, strNaturalAdvance, scale, characterGrid } = operationState;
  const { explicitBreaks: window, seaBreaks } = segment;
  if (!(available > 0) || !(seaBreaks || window)) return 0;
  const count = seaBreaks ? seaBreaks.length : window!.end - window!.start;
  const offsetAt = (index: number): number => seaBreaks ? seaBreaks[index]! : textBreakOffsetAt(window!, index);
  const fits = (index: number): boolean => {
    const offset = offsetAt(index);
    operationState.reservePrefixWork(offset);
    const natural = strNaturalAdvance(segment, segment.text.slice(0, offset));
    return fitsLineWidth(prospectiveSnapAdvance(segment, natural), available);
  };
  // Use the emergency splitter's bisection contract (canBisectPrefixFit).
  // Signed spacing outside the advance floor retains exact candidate
  // evaluation. Latin snap allocation is a monotone ceil map of
  // the same natural-prefix authority, even with an existing block; fits() uses
  // its actual prospective allocation.
  if (!canBisectPrefixFit(segment, characterGrid, scale)) {
    let selected = 0;
    for (let i = 0; i < count; i++) if (fits(i)) selected = offsetAt(i);
    return selected;
  }
  const index = lastFittingMonotoneIndex(count, fits);
  return index < 0 ? 0 : offsetAt(index);
}

export function performQueueEmergencyTail(
  operationState: PassOperationState,
  segment: LayoutTextSeg,
  split: number,
): void {
  const { breakerState } = operationState;

  breakerState.queue.unshift({
    ...segment,
    ...RESET_SLICED_TEXT_MEASUREMENT,
    text: segment.text.slice(split),
    ...slicedTextMetadata(segment, split, segment.text.length),
    seaBreaks: rebaseSeaBreaks(segment.seaBreaks, split),
    measuredWidth: 0,
    // The emergency split itself is now the legal line boundary. A source-
    // boundary glue marker protects only the first retained prefix; carrying
    // it onto the tail would make the next line overflow again.
    joinPrev: undefined,
    hardJoinPrev: undefined,
    src: advanceLineBoundary(segment.src!, split),
  });
}

function kinsokuLine(operationState: PassOperationState): KinsokuLine {
  const {
    breakerState, fitLatinSpaces, strAdvance, strNaturalAdvance, addToLine, lineEdgeRules: kinsoku,
  } = operationState;
  // WORD_KINSOKU_TABLES across spaces moves a word only where its whole-line
  // fit describes the line it moves to: no float exclusion can reach the
  // paragraph (a narrowed gap or a later narrower line would take it
  // instead), as the top-line allowance reads the same fact.
  const spaced = spacedKinsokuEdges(kinsoku,
    operationState.widthPolicy === 'bounded' && topLineAllowanceAvailable(operationState.wrapCtx));
  return {
    breakerState, kinsoku, ...(spaced ? { spaced } : {}),
    fitLatinSpaces, strAdvance, strNaturalAdvance, addToLine,
    lineStartAdvance: (leader, line, from, unit, following) =>
      performLineStartAdvance(operationState, leader, line, from, unit, following),
  };
}

/** WORD_KINSOKU_TABLES: the advance of `leader`, the items of `line` from
 * `from` on and then `unit` as the start of a line: linePlacement, the one
 * computation performAddToLine commits, folded over them from a line start
 * (no predecessor, no open script block), each item with the width it was
 * placed with (`leader` with its own measure, as a slice that leads a line
 * keeps no automatic gap), less the half cell
 * WORD_TOP_LINE_PUNCTUATION_COMPRESSION widens the line by (`following`
 * being what follows `leader`). On a snapToChars grid the unit's pieces
 * follow, each with the width placement would be given (a text piece its natural advance, a ruby
 * cell's pieces whole, their widening included), and what its caller's fit
 * adds to or takes from their measure (spaces it charges or leaves
 * hanging) applies after them. */
export function performLineStartAdvance(
  operationState: PassOperationState,
  leader: LayoutSeg,
  line: readonly LayoutSeg[],
  from: number,
  unit: FollowingUnit,
  following: Iterable<LayoutSeg>,
): number {
  let previous: LayoutSeg | undefined;
  let block: SnapBlockSummary | null = null;
  let total = 0;
  const place = (item: LayoutSeg, w: number): void => {
    const placed = linePlacement(operationState, item, w, previous, block);
    total += placed.penAdvancePx;
    block = placed.block;
    previous = item;
  };
  place(leader, 'text' in leader ? operationState.segNaturalAdvance(leader) + (leader.leadingWordBoundaryPx ?? 0)
    : leader.measuredWidth ?? 0);
  for (let index = from; index < line.length; index += 1) {
    const item = line[index]!;
    place(item, ('text' in item ? placedFitWidth.get(item) : undefined) ?? item.measuredWidth ?? 0);
  }
  // Without a snapToChars grid the unit's own placement is unchanged: it
  // follows the same item (the last moved one) as where it was measured,
  // so it takes the same gap and pair, and its width is its advance.
  if (operationState.snapPitchPx == null) return total + unit.width - topLineAllowance(leader, following, operationState);
  const text = unit.text();
  for (const piece of text.pieces) {
    if ('naturalPx' in piece) place(piece.segment, piece.naturalPx);
    // A placed unit's member (a ruby cell's piece) is placed whole, its
    // widening included.
    else if (placedUnitOf(piece.segment) && piece.text === piece.segment.text) {
      place(piece.segment, operationState.segNaturalAdvance(piece.segment) + (piece.segment.leadingWordBoundaryPx ?? 0));
    } else {
      const whole = piece.text === piece.segment.text;
      const probe = whole ? piece.segment : { ...measurementProbe(piece.segment, piece.text), snapGridNaturalWidthPx: undefined };
      place(probe, operationState.strNaturalAdvance(piece.segment, piece.text) + (probe.leadingWordBoundaryPx ?? 0));
    }
  }
  return total + unit.width - text.width - topLineAllowance(leader, following, operationState);
}

export function performRetractCurrentLineForLeadingKinsoku(
  operationState: PassOperationState,
  next: LayoutTextSeg,
  gluedMember?: { readonly unitStart: number },
  /** The unit `next` leads where it is more than its smallest legal head
   * (a ruby cell, placed whole). */
  nextUnit?: FollowingUnit,
): CrossRunKinsokuRetraction {
  const line = kinsokuLine(operationState);
  // The established rules a paragraph falls back to (paragraph-measure.ts)
  // retract for a forbidden leader only, wherever the line can end.
  if (!perLanguageTables(operationState.lineEdgeRules)) return retractLeadingKinsoku(line, next);
  // The line the text moves to: a whole continuation line, the moved text
  // and the unit after it measured as its start (lineStartAdvance).
  const wholeLine = lineFitWidth(operationState, operationState.breakerState.lineMaxWidth);
  // The unit `next` leads, measured once a boundary is tried, as placed
  // after the line's last item (with the WORD_KERNED_SPACE_PAIRS pair it
  // takes there): that item stays its predecessor on the next line.
  const placedWidth = (text: string): number => {
    const width = operationState.strAdvance(next, text);
    return width + kernedSpacePairAdvance(operationState, next, width);
  };
  let unit = nextUnit;
  const leadUnit = (): FollowingUnit => unit ??= (() => {
    const text = operationState.minimalLegalText(next);
    const width = placedWidth(text);
    return { width, text: () => ({ pieces: [{ segment: next, text }], width }) };
  })();
  // A glued member's unit would fit that line, led by its first item.
  const unitFits = (unitStart: number): boolean => {
    const width = placedWidth(next.text);
    return operationState.fitsMeasuredWidth(movedLineAdvance(line, unitStart)(
      { width, text: () => ({ pieces: [{ segment: next, text: next.text }], width }) }), wholeLine);
  };
  return retractLeadingKinsoku(line, next, gluedMember ? { unitFits: () => unitFits(gluedMember.unitStart) } : undefined,
    (moved) => operationState.fitsMeasuredWidth(moved(leadUnit()), wholeLine));
}

export function performRetractToUnprotectedBoundary(
  operationState: PassOperationState,
): CrossRunKinsokuRetraction {
  return retractToUnprotectedBoundary(kinsokuLine(operationState));
}

export function performRetractLineEndForbidden(
  operationState: PassOperationState,
  next: LayoutTextSeg,
  admits: (moved: MovedAdvance) => boolean,
): CrossRunKinsokuRetraction {
  return operationState.breakerState.mayRetractLine
    ? retractLineEndForbidden(kinsokuLine(operationState), next, admits) : { kind: 'none' };
}

export function performKeepLeadingKinsokuWithCurrentLine(
  operationState: PassOperationState,
  segment: LayoutTextSeg,
  h: number,
  asc: number,
  desc: number,
): boolean {
  const { breakerState, addToLine, strNaturalAdvance, queueEmergencyTail } = operationState;
  return keepLeadingKinsoku(
    breakerState,
    strNaturalAdvance,
    addToLine,
    queueEmergencyTail,
    segment,
    h,
    asc,
    desc,
  );
}
