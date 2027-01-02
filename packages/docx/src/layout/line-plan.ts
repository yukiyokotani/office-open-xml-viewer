// Places the measured segments of one line.
import { wordExactLineHighlightBand } from './paint-compatibility.js';
import { visualClusters } from './visual-cluster-geometry.js';
import { prepareSourceSpaceCells, type SourceSpaceCells } from './source-space-cells.js';
import { wordAlignedLineOffsetPt, wordLineEndJustification } from './line-compatibility.js';
import {
  wordLineEndSpaceHangs,
  wordRtlLineEndSpaceHangs,
  wordSoftLineJustifiesAtSpacesOnly,
  wordTabLeaderStandsOnGrid,
} from './line-compatibility.js';
import { distributeLineSlack as distributeProportionalSlack } from '@silurus/ooxml-core';
import {
  computeLineVisualOrder,
  computeLineSourceCellOrder,
  paragraphLineOrderModel,
  resolveAlignEdge,
  segmentsHaveRtl,
} from '../bidi-line.js';
import {
  distributeLineSlack,
  distributedDelta,
  justifiedGapCharacters,
  type SegStretch,
} from '../text-distribute.js';
import { computeKashidaDistribution } from '../kashida-justify.js';
import { deepFreezePlainData } from './plain-data.js';
import {
  leaderGlyphAt,
  leaderGlyphOrigins,
  groupedRunBorderFragments,
  retainedEmphasisGlyphs,
  retainedTextDecorations,
} from './retained-typography.js';
import type {
  LineLayout,
  ParagraphPlacement,
  TextDecorationLayout,
  TextPlacement,
} from './types.js';
import {
  coalesceAdjacentDecorations,
  joinRaisedUnderlines,
  mergedContinuousDecoration,
  overSideUnderlines,
  paintSpanStretches,
  sameContinuousDecoration,
  sameCoordinateWithinFloatingPrecision,
  trimTerminalUnderline,
  withDecorationClippedAt,
  withoutHangingSpaceDecoration,
} from './line-decorations.js';
import {
  finitePt,
  type MeasuredLinePlanSegment,
  type PlanLineInput,
  type RetainedTextGeometryPlan,
} from './line-plan-input.js';
import {
  centresWithoutOpportunity,
  distributeCharacterSlack,
  distributionSegments,
  endSpacesStayInLine,
  hangingSpaceVisibleLength,
  hasLogicalTailSpace,
  inStretchOrder,
  isLineEndSpaces,
  kashidaLevel,
  lineEndOpensCjkGaps,
  resolveRtlLineEndSpaces,
  type RtlInteriorSpace,
  segmentWidth,
  thaiProportionalClusterAdvance,
  trailingAdvancePt,
  withoutLatinIdeographicSpaces,
} from './line-slack.js';
import {
  contextualAdvance,
  contextualTextFloors,
  elongationKeepsRouteLanguage,
  flooredVerticalPaintOperations,
  flooredVisualPaintOperations,
  keepGraphemeSafeCuts,
  retainedRtlPaintOperations,
  retainedTextGeometry,
  withJoinedPieces,
} from './line-text-paint.js';
import { retainedColorString } from './paragraph-decoration.js';

function displayMathEdge(justification: string): 'left' | 'right' | 'center' {
  switch (justification) {
    case 'left': return 'left';
    case 'right': return 'right';
    case 'center':
    case 'centerGroup':
    default: return 'center';
  }
}

function lastTabSegmentIndex(segments: readonly MeasuredLinePlanSegment[]): number {
  for (let index = segments.length - 1; index >= 0; index -= 1) {
    if (segments[index]!.kind === 'tab') return index;
  }
  return -1;
}

/** Converts a measured line snapshot into final point-space visual geometry.
 * Bidi order, alignment, compression, justification, and tab advances are
 * resolved here; paint consumes the resulting placements without source access. */
export function planLine(input: PlanLineInput): LineLayout {
  let { line } = input;
  let segments = line.segments;
  const bidi = input.baseRtl || segmentsHaveRtl(segments);
  // An uncompressed line that holds right-to-left text and ends in a space is
  // planned without its fit plan, which counts that space nowhere.
  const lastSegment = segments.at(-1);
  if (bidi && line.gapPlan && !(line.justifiedCompressionPt! > 0)
    && lastSegment?.kind === 'text' && lastSegment.text.endsWith(' ')) {
    line = { ...line, gapPlan: undefined, justifiedCompressionPt: undefined };
  }
  // The existing character-spread gap model cannot place source space cells.
  const characterSpreadBidi = bidi && input.displayMathJustification === undefined
    && resolveAlignEdge(input.alignment, input.baseRtl) === 'justify'
    && wordLineEndJustification(input, line.endsWithBreak) === 'character';
  let naturalWidthPt = segments.reduce((sum, segment) => sum + segmentWidth(segment), 0);
  const lineLeftPt = input.paragraphXPt + line.xOffsetPt;
  // A margin-allocated tab cell widens this line's band past the trailing
  // indent; alignment and justification slack use that same band.
  const availableWidthPt = Math.min(input.availableWidthPt, line.availableWidthPt)
    + (line.marginExtensionPt ?? 0);
  const logicalStartOffsetPt = (!input.isFirstLine
    ? 0
    : input.numbering
      // A nothing or space suffix can start the body inside the hanging
      // region (§17.9.28), so the offset may be negative like a first indent.
      ? finitePt(input.numbering.bodyOffsetPt, 'numbering.bodyOffsetPt')
      : input.firstLineIndentPt ?? 0)
    // An end- or centre-aligned list label starts before its position.
    - (input.listLabelShiftPt ?? 0)
    // A line-start opening mark loses its leading half cell: the line starts
    // that much earlier, as the end-aligned label above does.
    - (input.lineStartCompressionPt ?? 0);
  const physicalStartOffsetPt = input.baseRtl ? 0 : logicalStartOffsetPt;
  const effectiveAvailableWidthPt = input.baseRtl
    ? availableWidthPt - logicalStartOffsetPt
    : availableWidthPt;
  let lineSlackPt = effectiveAvailableWidthPt - physicalStartOffsetPt
    - Math.max(naturalWidthPt, input.displayMathGroupWidthPt ?? 0);
  // Library policy: an equation wider than its line runs out at its end only,
  // so that its start can be read.
  if (input.displayMathJustification !== undefined) lineSlackPt = Math.max(0, lineSlackPt);
  const edge = input.displayMathJustification === undefined
    ? resolveAlignEdge(input.alignment, input.baseRtl)
    : displayMathEdge(input.displayMathJustification);
  const lineEndRule = edge === 'justify' ? wordLineEndJustification(input, line.endsWithBreak) : null;
  // Right-to-left lines keep word justification (WORD_LINE_END_JUSTIFICATION
  // measured character spreading on left-to-right lines only).
  const justification = lineEndRule === 'character' && bidi ? 'word' : lineEndRule;
  const applyJustify = justification !== null;
  const originalAfterLastTab = lastTabSegmentIndex(segments) + 1;
  // Stage 1 capability: only nonnegative natural word slack, or negative slack
  // funded by WORD_RTL_LINE_END_SPACE_HANGS. Accepted compression, character topology,
  // compatibility-shape provenance and rewrite-capable Kashida stay legacy.
  // One fine view owns UAX order, terminal classification, gaps and paint;
  // never choose it after measuring against a different coarse budget.
  let preparedSourceCells: ReturnType<typeof prepareSourceSpaceCells>;
  // The ordinary path pays one primitive presence check, not another source
  // scan. A selected bundle is atomic, so only its first receipt enables the
  // complete validation walk.
  const rtlVisibleFit = input.displayMathJustification === undefined
    && wordRtlLineEndSpaceHangs(input.baseRtl === true, input.wordWrap !== false);
  const softWrapped = !line.endsWithBreak && !input.isLastLine;
  // A left-to-right line hangs the space that lineLevelParts divided from its
  // right-to-left text; any other stays beside that text.
  const endSpacesHang = softWrapped && wordLineEndSpaceHangs(input.baseRtl, input.wordWrap !== false)
    && isLineEndSpaces(lastSegment);
  const chargedNativeUnits = segments[0]?.kind === 'text'
    && segments[0].nativeBaseDirection !== undefined
    && segments.every(segment => segment.kind === 'text' && segment.nativeBaseDirection !== undefined);
  // (Compatibility shape text keeps its established gaps; text ordered with its
  // paragraph, LIBREOFFICE_PARAGRAPH_BIDI, justifies as authored text does.)
  if (bidi && !characterSpreadBidi && (!input.runDirectionUnauthored
    || segments.some((segment) => segment.kind === 'text' && segment.bidiSpan !== undefined))
    && (justification === 'word' || justification === 'word-or-centre'
      || chargedNativeUnits)
    && kashidaLevel(input.alignment) === null
    // WORD_RTL_LINE_END_SPACE_HANGS admits a line by its visible prefix, so
    // only the hanging line-end space may take the slack below zero.
    && lineSlackPt + (rtlVisibleFit || endSpacesHang ? trailingAdvancePt(segments, (text) => text.replace(/ +$/u, '').length) : 0) >= -1e-6
    && line.gapPlan === undefined && line.justifiedCompressionPt === undefined) {
    // A source-tail SPACE needs an established terminal budget before this
    // representation can own its gaps: WORD_LINE_END_SPACE_HANGS and
    // WORD_RTL_LINE_END_SPACE_HANGS give every alignment one, and certified
    // fixed-band native units retain their charged tail SPACE.
    const terminalBudgetKnown = chargedNativeUnits || rtlVisibleFit || endSpacesHang;
    const hasTerminalSpace = hasLogicalTailSpace(segments);
    if (!hasTerminalSpace || terminalBudgetKnown) preparedSourceCells = prepareSourceSpaceCells(segments);
  }
  // WORD_RUBY_ALIGN_PLACEMENT: a ruby cell is one unit of the line's
  // reordering (bidi-line.ts withRubyCellIsolates). Its pieces follow one
  // another from the piece that carries the guide.
  let rubyCell = 0;
  const descriptors = segments.map(segment => {
    if (segment.kind === 'tab') return { isTab: true };
    if (segment.kind !== 'text') return {};
    if (segment.ruby || !segment.rubyBasePiece) rubyCell += 1;
    return {
      text: segment.text, rtl: segment.rtl, digitsAsAN: segment.digitsAsAN, runIsolate: segment.runIsolate,
      ...(segment.rubyBasePiece ? { rubyCell } : {}),
      ...(segment.bidiSpan ? { bidiSpan: segment.bidiSpan } : {}),
    };
  });
  const hasChargedNativeSpace = chargedNativeUnits
    && segments.some(segment => segment.kind === 'text' && segment.text.includes(' '));
  if (hasChargedNativeSpace && !preparedSourceCells) {
    throw new TypeError('Selected native source bundle lost projectable SPACE geometry');
  }
  const orderModel = paragraphLineOrderModel(input);
  // lineLevelParts divides no native unit. Before mode 15 the spaces that end
  // right-to-left text stay with it all the same.
  const nativeEndSpacesLeave = chargedNativeUnits && !(input.lineEndJustificationBeforeMode15 === true
    && lastSegment?.kind === 'text' && lastSegment.nativeBaseDirection === 'rtl');
  const resolved = preparedSourceCells
    ? computeLineSourceCellOrder(descriptors, preparedSourceCells.projection, input.baseRtl, orderModel,
      softWrapped && !isLineEndSpaces(lastSegment) && !nativeEndSpacesLeave)
    : undefined;
  if (hasChargedNativeSpace && resolved?.view !== 'cells') {
    throw new TypeError('Selected native source bundle lost its authored host projection');
  }
  const sourceCells: SourceSpaceCells | undefined = resolved?.view === 'cells'
    ? preparedSourceCells!.materialize() : undefined;
  /** Source cells carry no shaping request; their parent segment holds it. */
  const parentSegments = segments;
  if (sourceCells) segments = sourceCells.segments;
  const visual = resolved ? {
    order: resolved.order,
    // A validated SPACE uses its OWN level inside the ORIGINAL author span.
    // A rejected mixed visible island returns the order of the parents.
    rtl: sourceCells ? resolved.rtl.map((rtl, index) => sourceCells!.spaceOnly[index]
      ? (resolved.anchorLevels[index]! & 1) === 1 : rtl) : resolved.rtl,
  } : computeLineVisualOrder(descriptors, input.baseRtl, orderModel);
  // WORD_KASHIDA_LINE_FIT: soft-wrapped kashida and thaiDistribute lines
  // open no inter-CJK gaps.
  const softLineSpacesOnly = softWrapped && wordSoftLineJustifiesAtSpacesOnly(input.alignment);
  // Every line is justified only after its last tab: the stops before it keep
  // their positions (WORD_ALIGNED_TAB_CELL_FIT_BACK; soft-wrapped lines too).
  const afterLastTab = sourceCells?.parentCellStarts[originalAfterLastTab] ?? originalAfterLastTab;
  // WORD_RTL_LINE_END_SPACE_HANGS: the breaker admitted this right-to-left
  // line by its visible prefix, so its line-end U+0020 hangs past the line's
  // end edge and the visible text keeps the start edge.
  // The breaker's gate (wordJustifiedLineFit) is the same helper; a display
  // math line holds no line-end space.
  const rtlVisibleEdge = rtlVisibleFit;
  // The line-end spaces hang on the side where they are drawn; spaces drawn
  // between other segments cannot hang and stay in the line.
  // Those of a soft-wrapped left-to-right line that holds right-to-left text
  // hang at its right alone; none stands at its left (lineLevelParts).
  const endSpacesStay = softWrapped && !input.runDirectionUnauthored
    && endSpacesStayInLine(parentSegments, input.baseRtl, input.lineEndJustificationBeforeMode15 === true && !nativeEndSpacesLeave);
  const mixedLineEnd = bidi && softWrapped && !endSpacesStay && wordLineEndSpaceHangs(input.baseRtl, input.wordWrap !== false);
  const rtlLineEnd = rtlVisibleEdge || mixedLineEnd
    ? resolveRtlLineEndSpaces(segments, visual)
    : { rightPt: 0, leftPt: 0, interior: [] as RtlInteriorSpace[] };
  const rtlHangingSpacePt = rtlLineEnd.rightPt + rtlLineEnd.leftPt;
  // A justified line's admitted overflow first goes into its interior
  // line-end spaces, before ordinary justification sees the slack, so no
  // negative slack compresses the gaps around them (the remaining slack is
  // then spread and the spaces absorbed below).
  const rtlInteriorPt = rtlLineEnd.interior.reduce((sum, { widthPt }) => sum + widthPt, 0);
  const rtlInteriorAbsorbPt = applyJustify
    ? Math.min(rtlInteriorPt, Math.max(0, -(lineSlackPt + rtlHangingSpacePt))) : 0;
  // A lowKashida line keeps its line-end space inside the band while it fits
  // there, as a last line does: Word spreads lowKashida lines only in
  // part, and spreading the hanging space too moves them farther from it
  // (blk-0898-bidi-fit lowKashida rows). Only an overflow hangs.
  // So does a line whose spaces belong to it; other soft line ends hang theirs
  // whole under every alignment.
  const rtlHangsWhole = mixedLineEnd ? applyJustify
    : input.alignment !== 'lowKashida' && (softWrapped ? !endSpacesStay : applyJustify);
  const rtlHangCreditPt = rtlHangsWhole
    ? rtlHangingSpacePt : Math.min(rtlHangingSpacePt, Math.max(0, -lineSlackPt));
  const rtlJustifySlackBonusPt = rtlHangCreditPt + rtlInteriorAbsorbPt;
  const kashida = applyJustify ? kashidaLevel(input.alignment) : null;
  let kashidaAppliedPt = 0;
  if (kashida && lineSlackPt + rtlJustifySlackBonusPt > 0) {
    // Kashida rewrites one contextual paint operation. A segment already split
    // into cluster-origin operations, whose elongated text would reach the
    // WORD_CONDENSED_SPACING_ADVANCE_FLOOR, or whose elongated text fails the
    // proof its route language rests on (elongationKeepsRouteLanguage),
    // offers no elongation point; the slack is redistributed over the
    // remaining segments.
    const excluded = new Set<number>();
    const distribute = () => computeKashidaDistribution(
      segments.map((segment, segmentIndex) => segment.kind === 'text'
        && segmentIndex >= afterLastTab
        && segment.basePaintOps.length === 1
        && segment.basePaintOps[0]!.naturalAdvancePt === undefined
        && !excluded.has(segmentIndex)
        ? { text: segment.text }
        : {}),
      lineSlackPt + rtlJustifySlackBonusPt,
      kashida,
      (segmentIndex, text) => {
        const segment = segments[segmentIndex];
        if (segment?.kind !== 'text') return 0;
        return contextualAdvance(segment, text);
      },
    );
    let distribution = distribute();
    for (;;) {
      const floored = [...(distribution?.perSeg ?? [])]
        .filter(([segmentIndex, plan]) => {
          const segment = segments[segmentIndex];
          return segment?.kind === 'text' && (contextualTextFloors(segment, plan.text)
            || (segment.textShapeRequest?.canvasLanguagePin?.lang !== undefined
              && segment.textShapeRequest.canvasLanguagePin.lang !== null
              && !elongationKeepsRouteLanguage(segment, plan.text)));
        });
      if (floored.length === 0) break;
      for (const [segmentIndex] of floored) excluded.add(segmentIndex);
      distribution = distribute();
    }
    if (distribution) {
      segments = segments.map((segment, segmentIndex): MeasuredLinePlanSegment => {
        if (segment.kind !== 'text') return segment;
        const plan = distribution.perSeg.get(segmentIndex);
        if (!plan) return segment;
        const base = segment.basePaintOps[0];
        if (!base) throw new Error('Kashida acquisition requires a contextual text paint operation');
        return {
          ...segment,
          // Generated kashida text is an independent native request, never a
          // receipt for the original source-level shaping unit.
          nativeBaseDirection: undefined,
          nativeVisiblePrefix: undefined,
          measuredWidthPt: segment.measuredWidthPt + plan.advanceDeltaPx,
          kashidaInsertions: plan.insertions,
          basePaintOps: [{ ...base, text: plan.text, sourceMapping: 'kashida' }],
        };
      });
      naturalWidthPt += distribution.appliedPx;
      kashidaAppliedPt = distribution.appliedPx;
      lineSlackPt = distribution.residualPx - rtlJustifySlackBonusPt;
    }
  }
  // WORD_LINE_END_SPACE_HANGS: the spaces ending a line stand outside
  // justification and centre/right alignment. On a left-to-right line that
  // holds right-to-left text those drawn at the right of a soft line end do; a
  // space between a label and the right-to-left text it ends stays in the line.
  const hangingLineEndSpacePt = wordLineEndSpaceHangs(bidi, input.wordWrap !== false)
    ? trailingAdvancePt(segments, hangingSpaceVisibleLength)
    : mixedLineEnd ? rtlLineEnd.rightPt : 0;
  let lastDrawn = visual.order.length - 1;
  // Right-to-left text on a left-to-right line: the space that hangs at the
  // right follows the last gap.
  while (bidi && !input.baseRtl && lastDrawn > 0 && isLineEndSpaces(segments[visual.order[lastDrawn]!])) lastDrawn -= 1;
  const lastDrawnIndex = visual.order[lastDrawn] ?? -1;
  // `word-justification-leading-indent-exclusion`
  let firstContentIndex = 0;
  if (!bidi) {
    const found = segments.findIndex((segment) => segment.kind !== 'text' || /\S/.test(segment.text));
    firstContentIndex = found < 0 ? 0 : found;
  }

  let stretchByIndex: ReadonlyMap<number, SegStretch> | null = null;
  let perGapPt = 0;
  let distributedWidthPt = 0;
  const distSegments = distributionSegments(segments, bidi && !mixedLineEnd, input.wordWrap !== false);
  // WORD_JUSTIFIED_HANGING_MARK_OUTSIDE_BAND: the text before the mark fills
  // the band. Right-to-left lines are unmeasured.
  const hangingMarkPt = bidi ? 0 : line.hangingMarkPt ?? 0;
  // WORD_LINE_END_JUSTIFICATION: a word-justified line without any opportunity
  // is centred instead (mode-15 distribute).
  let centreUnjustified = false;
  // WORD_JUSTIFIED_STRETCH_ORDER. The kashida and Thai types keep one equal
  // share for every gap of theirs on a line without automatic gaps, and in
  // every line before mode 15.
  const beforeMode15 = input.lineEndJustificationBeforeMode15 === true;
  const eastAsianDefaultFont = input.eastAsianDefaultFont === true;
  const thai = input.alignment === 'thaiDistribute';
  const stretchesInOrder = kashida === null && !thai ? true
    : !beforeMode15 && segments.some((segment) => segment.kind === 'text' && segment.autoSpace !== undefined);
  const stretchOrder = { beforeMode15, gapsFirst: kashida === null, afterLastTab };
  // Ideographs and U+3000 open their boundaries with a space beside them too.
  const opensBesideSpaces = beforeMode15 || eastAsianDefaultFont;
  const plan = line.gapPlan;
  // The slack of a line fitted by its visible width: the hanging line-end
  // spaces that the fit dropped (a fitted, opaque U+3000 stays inside).
  const visibleSlackPt = plan
    ? effectiveAvailableWidthPt - physicalStartOffsetPt - plan.visibleWidthPx + hangingMarkPt : 0;
  if (justification === 'character' && !(line.justifiedCompressionPt! > 0)) {
    const justifySlackPt = lineSlackPt + hangingLineEndSpacePt + hangingMarkPt;
    // Cuts fall on retained cluster starts and seams on UAX #29 boundaries;
    // formatting seams that only forbid a line break still open a gap.
    const openings = distributeCharacterSlack(
      segments, justifySlackPt, firstContentIndex, visual.order,
      wordLineEndSpaceHangs(bidi, input.wordWrap !== false),
    );
    const distribution = stretchesInOrder && eastAsianDefaultFont
      ? inStretchOrder(openings, segments, justifySlackPt, stretchOrder) : openings;
    perGapPt = distribution?.perGap ?? 0;
    stretchByIndex = distribution?.perSeg ?? null;
    distributedWidthPt = distributedDelta(distribution);
    // A character by itself, in Word's layout (runDirectionUnauthored is
    // LibreOffice's) and without a list label.
    centreUnjustified = input.alignment === 'distribute' && distributedWidthPt <= 0 && justifySlackPt > 0
      && !input.runDirectionUnauthored && !input.numbering
      && segments.every((segment) => segment.kind === 'text' || segment.kind === 'anchor-host')
      && /^\s*\S\s*$/u.test(segments.map((segment) => segment.kind === 'text' ? segment.text : '').join(''));
  } else if (line.justifiedCompressionPt !== undefined
    && (line.justifiedCompressionPt > 0
      || (input.alignment !== 'distribute' && input.alignment !== 'lowKashida'
        && !(applyJustify && visibleSlackPt > 0)))) {
    // The added distribute/lowKashida capability owns admission and accepted
    // contraction only. Uncompressed lines retain their previous positive
    // geometry: source gaps inside opposite-direction run slices still lack
    // physical-edge ownership (#2090), so this scalar fit plan cannot replace
    // that expansion model.
    if (!plan) throw new Error('Justified line is missing its retained gap plan');
    naturalWidthPt = plan.visibleWidthPx;
    lineSlackPt = effectiveAvailableWidthPt - physicalStartOffsetPt - naturalWidthPt;
    if (applyJustify || line.justifiedCompressionPt > 0) {
      // Opportunities and measured advances belong to the breaker. No text or
      // width reconstruction may change its accepted line in retained planning.
      // A compressed line shrinks by its accepted overflow only; content
      // forced onto it afterwards, a hanging mark included, overflows the band.
      const justifySlackPt = line.justifiedCompressionPt > 0
        ? Math.max(lineSlackPt, -line.justifiedCompressionPt)
        : visibleSlackPt;
      // A line ended by a manual break, or a final distribute line, is
      // justified only after its last tab (WORD_LINE_END_JUSTIFICATION).
      // A compressed line keeps the opportunities its accepted fit used. If they
      // give less than the fit took, the line runs past the band by the rest;
      // the layout tests check where a narrowed line ends.
      const afterTab = line.justifiedCompressionPt > 0 ? 0 : afterLastTab;
      const gaps = afterTab > 0 ? plan.gaps.filter((gap) => gap.segIndex >= afterTab) : plan.gaps;
      const distribution = keepGraphemeSafeCuts(distributeProportionalSlack([], justifySlackPt, {
        gapModel: {
          gaps,
          state: {
            ...plan.scan,
            // The fit's sum, without gaps before a hanging U+3000 tail.
            naturalGapSum: afterTab > 0 ? gaps.reduce((sum, gap) => sum + gap.naturalPx, 0) : plan.S,
          },
        },
        proportional: true,
      }), segments);
      stretchByIndex = distribution?.perSeg ?? null;
      distributedWidthPt = distributedDelta(distribution);
    }
    if (mixedLineEnd) {
      naturalWidthPt += rtlInteriorPt;
      lineSlackPt -= rtlInteriorPt;
    }
  } else if (applyJustify) {
    const justifySlackPt = plan ? visibleSlackPt
      : lineSlackPt + (bidi ? rtlJustifySlackBonusPt : hangingLineEndSpacePt) + hangingMarkPt;
    const stretches = justifySlackPt > 0;
    const inOrder = stretches && stretchesInOrder;
    // A line ended by a manual break, or a final distribute line, is justified
    // only after its last tab (WORD_LINE_END_JUSTIFICATION).
    let distribution = keepGraphemeSafeCuts(distributeLineSlack(
      // (In stretch order only the openings are read, however small the slack.)
      opensBesideSpaces || bidi || kashida !== null || thai ? distSegments : withoutLatinIdeographicSpaces(distSegments),
      inOrder ? Math.max(1, justifySlackPt) : justifySlackPt, Math.max(firstContentIndex, afterLastTab),
      bidi ? lastDrawnIndex : segments.length,
      -(line.baselinePt - line.topPt) * .25,
      // A justified line ended by a manual break opens only space gaps under
      // the kashida types and pre-15 thaiDistribute (WORD_LINE_END_JUSTIFICATION).
      // A soft-wrapped line does too under the kashida types and
      // thaiDistribute, so a space-free CJK line keeps its natural width
      // (WORD_KASHIDA_LINE_FIT).
      stretches
        && !((line.endsWithBreak || (input.isLastLine && input.endsAtHardBreak === true))
          && !lineEndOpensCjkGaps(input))
        && !softLineSpacesOnly,
      thai && stretches,
      // Only soft-wrapped and manual-break-ended lines were measured; a piece
      // ended by a page or column break keeps the equal spread.
      input.thaiProportionalSpread === true
        && stretches && (line.endsWithBreak || !input.isLastLine)
        ? thaiProportionalClusterAdvance(segments, bidi)
        : undefined,
      justifiedGapCharacters(input.alignment, input.justifiesWordSpacesOnly === true),
      opensBesideSpaces,
    ), segments);
    if (inOrder) {
      if (distribution && input.alignment === 'distribute' && eastAsianDefaultFont && !bidi) {
        distribution = distributeCharacterSlack(segments, justifySlackPt, firstContentIndex, visual.order,
          wordLineEndSpaceHangs(bidi, input.wordWrap !== false));
      }
      distribution = inStretchOrder(distribution, segments, justifySlackPt, stretchOrder);
    }
    perGapPt = distribution?.perGap ?? 0;
    stretchByIndex = distribution?.perSeg ?? null;
    distributedWidthPt = distributedDelta(distribution);
    centreUnjustified = justification === 'word-or-centre' && distributedWidthPt <= 0 && stretches
      && centresWithoutOpportunity(segments, distSegments, bidi, firstContentIndex) && afterLastTab === 0;
  }

  // WORD_RTL_LINE_END_SPACE_HANGS admitted this line by its visible width.
  // Where rtlHangsWhole, the line-end spaces hang outside the band in full;
  // elsewhere they stay inside while they fit and only the overflow hangs,
  // right side first. Overflow left after hanging is absorbed into
  // the spaces drawn between segments: the next segment on each one's drawn
  // side moves over it, so the visible text stays inside the band.
  let rtlRightHangPt = 0;
  // What an unjustified line hangs past its edges beyond any overflow.
  let looseLeftPt = 0;
  let looseRightPt = 0;
  if (rtlVisibleEdge || mixedLineEnd) {
    const overflowPt = distributedWidthPt - lineSlackPt;
    rtlRightHangPt = rtlHangsWhole ? rtlLineEnd.rightPt : Math.min(Math.max(0, overflowPt), rtlLineEnd.rightPt);
    const leftHangPt = rtlHangsWhole
      ? rtlLineEnd.leftPt
      : Math.min(Math.max(0, overflowPt - rtlRightHangPt), rtlLineEnd.leftPt);
    if (rtlVisibleEdge && rtlHangsWhole && !applyJustify) [looseLeftPt, looseRightPt] = [leftHangPt, rtlRightHangPt];
    let residualPt = overflowPt - rtlRightHangPt - leftHangPt;
    for (const { owner, widthPt } of rtlLineEnd.interior) {
      if (!(residualPt > 1e-9)) break;
      const absorbPt = Math.min(residualPt, widthPt);
      const merged = new Map(stretchByIndex ?? []);
      const previous = merged.get(owner);
      const ownedPt = previous?.trailingGap ? previous.trailingDelta ?? perGapPt : 0;
      merged.set(owner, {
        splitBefore: previous?.splitBefore ?? [],
        internalStretch: previous?.internalStretch ?? 0,
        ...(previous?.gapDeltas ? { gapDeltas: previous.gapDeltas } : {}),
        trailingGap: true,
        trailingDelta: ownedPt - absorbPt,
      });
      stretchByIndex = merged;
      distributedWidthPt -= absorbPt;
      residualPt -= absorbPt;
    }
  }
  // WORD_FLOAT_GAP_FLOW aligns the visible word edge, while
  // the trailing separator remains source-owned. Its advance must not shift
  // centred/right-aligned gap text. Other soft-wrapped lines exclude their
  // trailing U+0020 (WORD_LINE_END_SPACE_HANGS).
  const trailingSeparatorPt = line.availableWidthPt < input.availableWidthPt && !bidi
    ? trailingAdvancePt(segments, (text) => text.trimEnd().length)
    : hangingLineEndSpacePt;
  // WORD_ALIGNED_TAB_CELL_FIT_BACK: an end/center/decimal cell fitted with no
  // gap slides toward its stop by the room the line leaves (visible width),
  // never past its stop-aligned gap. A justified line that distributed its
  // slack keeps the gap empty, kashida elongation included (the measured
  // lowKashida rows justify such a line; its slack is not the gap's). Only the
  // line's last tab is elastic: widening an earlier one would move the later
  // stops (placement never defers a cell that a later tab ends;
  // break-opportunities alignedCellEndsAtTab).
  if (distributedWidthPt <= 0 && kashidaAppliedPt <= 0 && !centreUnjustified) {
    const elasticIndex = lastTabSegmentIndex(segments);
    const elastic = segments[elasticIndex];
    if (elastic?.kind === 'tab' && (elastic.alignedGapLimitPt ?? 0) > 0) {
      const takePt = Math.max(0, Math.min(elastic.alignedGapLimitPt!, lineSlackPt + trailingSeparatorPt));
      if (takePt > 0) {
        segments = segments.map((segment, segmentIndex) => segmentIndex === elasticIndex && segment.kind === 'tab'
          ? { ...segment, measuredWidthPt: segment.measuredWidthPt + takePt }
          : segment);
        naturalWidthPt += takePt;
        lineSlackPt -= takePt;
      }
    }
  }
  const drawnWidthPt = naturalWidthPt + distributedWidthPt;
  const alignmentSlackPt = lineSlackPt - distributedWidthPt + trailingSeparatorPt;
  const authoredAlignmentOffsetPt = edge === 'right'
    ? alignmentSlackPt + looseRightPt
    : edge === 'center' || centreUnjustified
      ? (alignmentSlackPt + looseRightPt - looseLeftPt) / 2
      // A right-to-left justified line that distributes nothing (a single word,
      // or a label alone before a tab moved by WORD_TAB_GLUED_TO_FOLLOWING_TEXT,
      // soft-wrapped or not) stays at its start edge (blk-0898-tabs-move R rows).
      : edge === 'justify' && input.baseRtl && (rtlVisibleEdge || !applyJustify || distributedWidthPt <= 0)
        // Right-hanging line-end spaces pass the start edge; the visible text
        // keeps it (blk-0898-kfit6 final lines keep their space inside).
        ? alignmentSlackPt + rtlRightHangPt
        : -looseLeftPt;
  const naturalAlignmentOffsetPt = input.baseRtl || input.unwrapped ? authoredAlignmentOffsetPt
    : wordAlignedLineOffsetPt(authoredAlignmentOffsetPt, -looseLeftPt);
  const lineStartPt = lineLeftPt + physicalStartOffsetPt;
  const alignmentOffsetPt = input.decimalAutoTabPt === undefined
    ? naturalAlignmentOffsetPt
    : Math.max(0, input.paragraphXPt + input.decimalAutoTabPt - drawnWidthPt - lineStartPt);
  let xPt = lineStartPt + alignmentOffsetPt;
  if (rtlVisibleEdge && input.decimalAutoTabPt === undefined) {
    // WORD_RTL_LINE_END_SPACE_HANGS admitted the line by its visible width:
    // whatever the alignment, the line-end spaces drawn at either extreme
    // may stand outside the band, the visible text may not (as the unjustified
    // placement above hangs only the overflow). The correction applies only
    // where those spaces explain the whole overflow, so a tab displaced past
    // the band keeps Word's geometry.
    const bandEndPt = lineStartPt + effectiveAvailableWidthPt - physicalStartOffsetPt;
    const hangPt = rtlLineEnd.leftPt + rtlLineEnd.rightPt;
    const endOverflowPt = xPt + drawnWidthPt - rtlLineEnd.rightPt - bandEndPt;
    const startOverflowPt = lineStartPt - (xPt + rtlLineEnd.leftPt);
    if (endOverflowPt > 1e-9 && endOverflowPt <= hangPt + 1e-9 && startOverflowPt + endOverflowPt <= 1e-9) {
      xPt -= endOverflowPt;
    } else if (startOverflowPt > 1e-9 && startOverflowPt <= hangPt + 1e-9 && endOverflowPt + startOverflowPt <= 1e-9) {
      xPt += startOverflowPt;
    }
  }
  const placements: ParagraphPlacement[] = [];
  let hasRubyGuide = false;
  const shiftedUnderlines = new Map<number, 'super' | 'sub'>();
  const terminalDecorationTrims = new Map<number, Readonly<{ trimPt: number; fromPt: number }>>();
  for (const segmentIndex of visual.order) {
    const segment = segments[segmentIndex];
    if (!segment) continue;
    const stretch = stretchByIndex?.get(segmentIndex);
    // Each atomic source-space cell owns its existing positive allocation.
    // Non-space cuts and every legacy/negative path keep their old plan.
    const trailingDeltaPt = stretch?.trailingGap ? stretch.trailingDelta ?? perGapPt : 0;
    const sourceSpaceDeltaPt = sourceCells?.spaceOnly[segmentIndex] && trailingDeltaPt > 0
      ? trailingDeltaPt : 0;
    const geometryStretch = sourceSpaceDeltaPt > 0 && stretch
      ? { ...stretch, trailingGap: false, trailingDelta: 0 } : stretch;
    const internalStretchPt = geometryStretch?.internalStretch ?? 0;
    // Moving Q external into its atomic source cell preserves W+I+T.
    const widthPt = segmentWidth(segment) + internalStretchPt + sourceSpaceDeltaPt;
    if (segment.kind === 'tab') {
      const bounds = { xPt, yPt: line.topPt, widthPt: segment.measuredWidthPt, heightPt: line.advancePt };
      const baselinePt = line.baselinePt - (segment.raisePt ?? 0);
      const tabDecorations = segment.underline
        ? retainedTextDecorations({
            origin: { xPt, yPt: baselinePt },
            advancePt: segment.measuredWidthPt,
            color: segment.underline.color,
            underline: segment.underline,
          })
        : undefined;
      // The tab's own font box centres its over-side underline.
      const decorations = input.underlineOverSide && segment.underline
        ? overSideUnderlines(
            tabDecorations,
            baselinePt + (segment.underline.base.descentPt - segment.underline.base.ascentPt) / 2,
          )
        : tabDecorations;
      placements.push({
        kind: 'tab', range: segment.range,
        ...(segment.sourceRunIndex === undefined ? {} : { sourceRunIndex: segment.sourceRunIndex }),
        bounds,
        advancePt: segment.measuredWidthPt,
        leader: segment.leader,
        ...(decorations?.length ? { decorations } : {}),
        ...(segment.leader === 'none' ? {} : segment.leaderShape ? {
          ...(wordTabLeaderStandsOnGrid(input.baseRtl) ? { leaderGrid: {
            advancePt: segment.leaderShape.advancePt,
            glyph: leaderGlyphAt({ baselinePt, ...segment.leaderShape })(xPt),
          } } : {}),
          leaderGlyphs: leaderGlyphOrigins({
            interval: bounds,
            baselinePt,
            onGrid: wordTabLeaderStandsOnGrid(input.baseRtl),
            ...segment.leaderShape,
          }),
        } : {}),
      });
    } else if (segment.kind === 'resource') {
      placements.push({
        kind: 'resource', range: segment.range,
        ...(segment.sourceRunIndex === undefined
          ? {} : { sourceRunIndex: segment.sourceRunIndex }),
        resourceKey: segment.resourceKey, resourceKind: segment.resourceKind,
        ...(segment.orientation ? { orientation: segment.orientation } : {}),
        bounds: {
          xPt: xPt + (segment.leftOffsetPt ?? 0), yPt: line.baselinePt + segment.topOffsetPt,
          widthPt: segment.widthPt, heightPt: segment.heightPt,
        },
        ...(segment.rotationDeg === undefined ? {} : { rotationDeg: segment.rotationDeg }),
        ...(segment.clipToLine ? { lineClip: {
          topPt: line.topPt - (line.baselinePt + segment.topOffsetPt),
          bottomPt: line.topPt + line.advancePt - (line.baselinePt + segment.topOffsetPt),
        } } : {}),
        ...(segment.escapesCellClip ? { escapesCellClip: true as const } : {}),
        advancePt: segment.measuredWidthPt,
      });
    } else if (segment.kind === 'unavailable-resource' || segment.kind === 'inline-drawing') {
      placements.push({
        kind: 'drawing',
        range: segment.range,
        drawingId: segment.drawingId,
        sourceRunIndex: segment.sourceRunIndex,
        bounds: {
          xPt: xPt + (segment.leftOffsetPt ?? 0),
          yPt: line.baselinePt + segment.topOffsetPt,
          widthPt: segment.widthPt,
          heightPt: segment.heightPt,
        },
        ...(segment.kind === 'unavailable-resource' && segment.clipToLine ? { lineClip: {
          topPt: line.topPt - (line.baselinePt + segment.topOffsetPt),
          bottomPt: line.topPt + line.advancePt - (line.baselinePt + segment.topOffsetPt),
        } } : {}),
        ...(segment.escapesCellClip ? { escapesCellClip: true as const } : {}),
        advancePt: segment.measuredWidthPt,
      });
    } else if (segment.kind === 'anchor-host') {
      placements.push({
        kind: 'anchor-host', range: segment.range,
        bounds: { xPt, yPt: line.topPt, widthPt: 0, heightPt: line.advancePt },
        baselinePt: line.baselinePt,
        ...(segment.sourceMetrics ? { sourceMetrics: segment.sourceMetrics } : {}),
        ...(segment.anchorOccurrenceId ? { anchorOccurrenceId: segment.anchorOccurrenceId } : {}),
        ...(segment.noteReference ? { noteReference: segment.noteReference } : {}),
      });
    } else {
      const {
        measuredWidthPt: _measuredWidthPt,
        characterGridDeltaPt: _characterGridDeltaPt,
        breakBefore: _breakBefore,
        rtl: _rtl,
        digitsAsAN: _digitsAsAN,
        runIsolate: _runIsolate,
        bidiSpan: _bidiSpan,
        fixedPitch: _fixedPitch,
        listLabel: _listLabel,
        widestSpacePt: _widestSpacePt,
        decorationTerminalAdvancePt,
        textLayoutService: _textLayoutService,
        textShapeRequest: _textShapeRequest,
        autoSpace: _autoSpace,
        leadingSeamPairPt: _leadingSeamPairPt,
        selectedFaceFontBox,
        retainedGeometry,
        levelUniformSplitPaint,
        paintPlan,
        direction: _direction,
        nativeBaseDirection: _nativeBaseDirection,
        nativeVisiblePrefix: _nativeVisiblePrefix,
        ...style
      } = segment;
      const geometry = retainedTextGeometry(segment, geometryStretch, perGapPt);
      const textGeometry = sourceSpaceDeltaPt > 0 ? {
        ...geometry,
        clusters: [{ ...geometry.clusters[0]!, advancePt: geometry.clusters[0]!.advancePt + sourceSpaceDeltaPt }],
      } : geometry;
      const direction = !sourceCells?.spaceOnly[segmentIndex] && segment.nativeBaseDirection !== undefined
        ? segment.nativeBaseDirection : visual.rtl[segmentIndex] ? 'rtl' : 'ltr';
      const trailingWhitespaceStart = segment.text.trimEnd().length;
      const rtlLeadingGapPt = direction === 'rtl' && !sourceCells?.spaceOnly[segmentIndex]
        ? (style.fitText?.trailingPadPt ?? 0) + textGeometry.clusters
            .filter((cluster) => cluster.range.start >= segment.range.start + trailingWhitespaceStart)
            .reduce((sum, cluster) => sum + cluster.advancePt, 0)
        : 0;
      const placedPaintOps = ((textGeometry.paintOps[0]?.writingMode ?? 'horizontal-tb') !== 'horizontal-tb'
        ? flooredVerticalPaintOperations
        : flooredVisualPaintOperations)(
        textGeometry.paintOps.map((operation) => ({ ...operation, direction })),
        textGeometry.clusters,
        segment.text,
        segment.range.start,
        direction,
        segment.range.start + trailingWhitespaceStart,
        levelUniformSplitPaint === true,
      );
      const parent = sourceCells
        ? parentSegments[sourceCells.projection[segmentIndex]!.parentIndex]! : segment;
      const paintOps = withJoinedPieces(segment, parent.kind === 'text' ? parent : segment, direction === 'rtl'
        ? retainedRtlPaintOperations(placedPaintOps, textGeometry.clusters)
        : placedPaintOps, textGeometry.clusters, segment.range.start + trailingWhitespaceStart);
      // `word-run-decoration-justified-advance`
      const ownedTrailingSlackPt = geometryStretch?.trailingGap ? geometryStretch.trailingDelta ?? perGapPt : 0;
      const origin = { xPt: xPt + rtlLeadingGapPt, yPt: line.baselinePt };
      const baselineOffsetPt = textGeometry.paintOps[0]?.offset.yPt ?? 0;
      const geometryOrigin = {
        xPt,
        yPt: line.baselinePt + baselineOffsetPt,
      };
      const runDecorations = retainedGeometry
        ? retainedTextDecorations({
            origin: geometryOrigin,
            advancePt: widthPt + ownedTrailingSlackPt,
            color: retainedColorString(style.color),
            ...(retainedGeometry.underline ? { underline: retainedGeometry.underline } : {}),
            ...(retainedGeometry.strike ? { strike: retainedGeometry.strike } : {}),
          })
        : style.decorations;
      // (A mark takes the colour of the run its cluster is in; the marks are
      // asked for in source order.)
      let markSpan = 0;
      const emphasisGlyphs = (
        plan: NonNullable<RetainedTextGeometryPlan['emphasis']>,
        glyphStartsPt?: readonly number[],
      ) => retainedEmphasisGlyphs({
        authored: plan.authored,
        glyph: plan.glyph,
        origin: {
          xPt: origin.xPt,
          yPt: line.baselinePt + baselineOffsetPt,
        },
        clusters: textGeometry.clusters,
        clusterInk: plan.clusterInk,
        mark: plan.mark,
        scaleX: segment.basePaintOps[0]?.scaleX ?? 1,
        ...(glyphStartsPt ? { glyphStartsPt } : {}),
        ...(paintPlan ? { colorAt: (offset: number) => {
          if (offset < paintPlan[markSpan]!.range.start) markSpan = 0;
          while (markSpan < paintPlan.length - 1 && paintPlan[markSpan]!.range.end <= offset) markSpan += 1;
          return paintPlan[markSpan]!.color;
        } } : {}),
      });
      const emphasis = retainedGeometry?.emphasis ? {
        authored: retainedGeometry.emphasis.authored,
        glyphs: emphasisGlyphs(retainedGeometry.emphasis),
      } : undefined;
      const highlightFontBox = selectedFaceFontBox ?? retainedGeometry?.base;
      // The run's own font box centres its over-side underline.
      const decorations = input.underlineOverSide
        ? overSideUnderlines(
            runDecorations,
            highlightFontBox
              ? line.baselinePt + baselineOffsetPt + (highlightFontBox.descentPt - highlightFontBox.ascentPt) / 2
              : line.topPt + line.advancePt / 2,
          )!
        : runDecorations;
      const highlightBounds = highlightFontBox ? {
        xPt,
        yPt: line.baselinePt + baselineOffsetPt - highlightFontBox.ascentPt,
        widthPt: widthPt + ownedTrailingSlackPt,
        heightPt: highlightFontBox.ascentPt + highlightFontBox.descentPt,
      } : {
        xPt,
        yPt: line.topPt,
        widthPt: widthPt + ownedTrailingSlackPt,
        heightPt: line.advancePt,
      };
      const fillBand = (highlighted: boolean) => {
        if (!input.exactLineSpacing) return { yPt: highlightBounds.yPt, heightPt: highlightBounds.heightPt };
        if (!highlighted) return { yPt: line.topPt, heightPt: line.advancePt };
        return wordExactLineHighlightBand(highlightBounds, line);
      };
      const penOrdered: TextPlacement = {
        ...style,
        kind: 'text',
        origin,
        // Source spaces now own their expansion in this same retained box.
        // Text-run projection uses it unchanged. The transparent DOM layer's
        // existing lack of per-space CSS pitch is not a new hit-test promise.
        bounds: { xPt, yPt: line.topPt, widthPt, heightPt: line.advancePt },
        highlightBounds,
        advancePt: widthPt,
        clusters: textGeometry.clusters,
        ...(segment.kashidaInsertions ? { kashidaInsertions: segment.kashidaInsertions } : {}),
        paintOps,
        decorations,
        ...(emphasis ? { emphasis } : {}),
        direction,
        ...(ownedTrailingSlackPt !== 0 ? { ownedTrailingSlackPt } : {}),
        ...((style.highlight || style.background) ? {
          highlightFragments: [{
            // Word for Mac PDF run shading (§17.3.2.32) follows the selected
            // font box for auto and atLeast spacing, centered inside any
            // larger line-grid allocation. With exact spacing it fills the
            // fixed line box. Highlighting (§17.3.2.15) hugs the selected
            // font box and stays inside the line box of exact spacing
            // (WORD_EXACT_LINE_HIGHLIGHT).
            rect: { ...highlightBounds, ...fillBand(style.highlight != null) },
            color: style.highlight ?? style.background!,
          }],
        } : {}),
        ...(style.ruby ? {
          ruby: {
            ...style.ruby,
            paintOps: style.ruby.paintOps.map((operation) => ({
              ...operation,
              origin: {
                xPt: operation.origin.xPt + xPt
                  + (widthPt - segment.measuredWidthPt) / 2,
                yPt: operation.origin.yPt + line.baselinePt,
              },
            })),
          },
        } : {}),
      };
      // §17.3.2.12: a mark stands over its own character. A piece with
      // right-to-left text paints its clusters in visual order
      // (visualClusters), so the marks are placed from where the glyphs are
      // drawn, not from the logical pens.
      const painted = emphasis && retainedGeometry?.emphasis ? visualClusters(penOrdered) : null;
      const placed: TextPlacement = painted && retainedGeometry?.emphasis ? {
        ...penOrdered,
        emphasis: {
          ...emphasis!,
          // The glyph's left edge: its pen, or in a right-to-left cluster
          // (drawn from the right of its advance) its advance from there.
          glyphs: emphasisGlyphs(retainedGeometry.emphasis, penOrdered.clusters.map((cluster, index) => {
            const startPt = xPt + painted.startsPt[index]!;
            const advancePt = painted.advancesPt[index]!;
            return painted.odd[index]
              ? startPt + advancePt - (cluster.glyphAdvancePt ?? advancePt) - (cluster.glyphOffsetPt ?? 0)
              : startPt + (cluster.glyphOffsetPt ?? 0);
          })),
        },
      } : penOrdered;
      // FORMATTING_SEAM_NO_BREAK: the piece keeps the geometry of the one
      // text; each run's stretch of it takes that run's colour, decoration
      // and background (TextPlacement.paintSpans).
      const spanLayout = paintPlan ? paintSpanStretches(placed, paintPlan, widthPt + ownedTrailingSlackPt) : undefined;
      const stretches = spanLayout?.stretches;
      const spanned: TextPlacement = !stretches || !paintPlan ? placed : (() => {
        const spanDecorations: TextDecorationLayout[] = [];
        const fragments: NonNullable<TextPlacement['highlightFragments']>[number][] = [];
        for (const stretch of stretches) {
          const span = paintPlan[stretch.span]!;
          const rect = {
            ...fillBand(span.highlight != null),
            xPt: xPt + stretch.fromPt, widthPt: stretch.toPt - stretch.fromPt,
          };
          if (span.background) fragments.push({ rect, color: span.background });
          if (!span.geometry) continue;
          for (const decoration of retainedTextDecorations({
            origin: { xPt: xPt + stretch.fromPt, yPt: geometryOrigin.yPt },
            advancePt: stretch.toPt - stretch.fromPt,
            color: retainedColorString(span.color),
            ...(span.geometry.underline ? { underline: span.geometry.underline } : {}),
            ...(span.geometry.strike ? { strike: span.geometry.strike } : {}),
          })) {
            // Stretches of one rule are one rule, as adjacent runs' are
            // (coalesceAdjacentDecorations).
            const prior = spanDecorations.findIndex((candidate) => sameContinuousDecoration(candidate, decoration));
            if (prior < 0) spanDecorations.push(decoration);
            else spanDecorations[prior] = mergedContinuousDecoration(
              spanDecorations[prior]!, decoration, input.underlineOverSide === true);
          }
        }
        // `word-snap-to-chars-terminal-underline` where the piece's text
        // goes on in a run that does not continue the rule.
        // (Stretches of a piece painted in visual order are not in the
        // order of the pens the terminal advance counts from.)
        if (direction === 'ltr' && !visualClusters(placed)) {
          stretches.forEach((stretch, at) => {
            const span = paintPlan[stretch.span]!;
            const terminalPt = span.terminalAdvancePt;
            if (terminalPt === undefined || at === stretches.length - 1 || !(stretch.toPt > terminalPt)) return;
            // (§17.15.3.8 ulTrailSpace, as for a piece's end below.)
            if (input.ulTrailSpace === true
              && /\s$/u.test(placed.text.slice(0, span.range.end - placed.range.start))) return;
            // (Every stroke of the rule that ends with the stretch.)
            spanDecorations.forEach((decoration, index) => {
              if (decoration.kind === 'underline'
                && sameCoordinateWithinFloatingPrecision(decoration.to.xPt, xPt + stretch.toPt)) {
                spanDecorations[index] = trimTerminalUnderline(decoration, stretch.toPt - terminalPt);
              }
            });
          });
        }
        const { highlight: _highlight, background: _background, highlightFragments: _fragments, ...unpainted } = placed;
        // (A span that owns no cluster has no stretch and is not published.)
        const intervals: { fromPt: number; toPt: number }[][] = [];
        for (const { span, fromPt, toPt } of stretches) (intervals[span] ??= []).push({ fromPt, toPt });
        // Its clusters, by index in the piece (TextPlacement.paintSpans).
        const owned: { start: number; end: number }[] = [];
        spanLayout!.owners.forEach((span, cluster) => {
          if (owned[span]) owned[span].end = cluster + 1;
          else owned[span] = { start: cluster, end: cluster + 1 };
        });        return {
          ...unpainted,
          ...(fragments.length > 0 ? { highlightFragments: fragments } : {}),
          decorations: input.underlineOverSide
            ? overSideUnderlines(
                spanDecorations,
                highlightFontBox
                  ? line.baselinePt + baselineOffsetPt + (highlightFontBox.descentPt - highlightFontBox.ascentPt) / 2
                  : line.topPt + line.advancePt / 2,
              )!
            : spanDecorations,
          paintSpans: paintPlan.flatMap((span, index) => intervals[index] ? [{
            clusters: owned[index]!, sourceRunIndex: span.sourceRunIndex, color: span.color,
            ...(span.background ? { background: span.background } : {}),
            intervals: intervals[index],
          }] : []),
        };
      })();
      // `word-snap-to-chars-terminal-underline`
      const terminalDecorationTrimPt = decorationTerminalAdvancePt === undefined
        ? 0
        : Math.max(
            0,
            widthPt + ownedTrailingSlackPt - decorationTerminalAdvancePt,
          );
      // The physical end of a bidi line is not the logical run tail. Keep this
      // compatibility path scoped to horizontal LTR text.
      if (direction === 'ltr' && terminalDecorationTrimPt > 0) {
        terminalDecorationTrims.set(placements.length, {
          trimPt: terminalDecorationTrimPt,
          // (Of a piece in several paints: the rule under its text's end.)
          fromPt: stretches ? xPt + stretches.at(-1)!.fromPt : Number.NEGATIVE_INFINITY,
        });
      }
      if (placed.ruby) hasRubyGuide = true;
      // (The runs of one piece have one vertical alignment.)
      const shift = (retainedGeometry?.underline
        ?? paintPlan?.find((span) => span.geometry?.underline)?.geometry?.underline)?.vertAlign;
      if (shift) shiftedUnderlines.set(placements.length, shift);
      placements.push(spanned);
    }
    xPt += widthPt;
    if (geometryStretch?.trailingGap) xPt += geometryStretch.trailingDelta ?? perGapPt;
  }
  // WORD_RUBY_ALIGN_PLACEMENT: a guide's origins run along the line from
  // the start of its cell. The cell is every piece of the base, and a
  // right-to-left base places its later pieces before its first, so the
  // cell starts at its leading piece on the line, not at its first in
  // source order.
  if (hasRubyGuide) {
    const laterPieces = new Map<number, TextPlacement>();
    for (const placement of placements) {
      if (placement.kind === 'text' && placement.rubyBasePiece && !placement.ruby) {
        laterPieces.set(placement.range.start, placement);
      }
    }
    placements.forEach((first, index) => {
      if (first.kind !== 'text' || !first.ruby) return;
      let startPt = first.bounds.xPt;
      for (let piece = laterPieces.get(first.range.end); piece;
        piece = piece.range.end > piece.range.start ? laterPieces.get(piece.range.end) : undefined) {
        startPt = Math.min(startPt, piece.bounds.xPt);
      }
      const shiftPt = startPt - first.bounds.xPt;
      if (shiftPt === 0) return;
      placements[index] = {
        ...first,
        ruby: {
          ...first.ruby,
          paintOps: first.ruby.paintOps.map((operation) => ({
            ...operation, origin: { xPt: operation.origin.xPt + shiftPt, yPt: operation.origin.yPt },
          })),
        },
      };
    });
  }
  joinRaisedUnderlines(placements, shiftedUnderlines);
  // WORD_LINE_END_SPACE_HANGS: no decoration over the hanging line-end
  // spaces; with ulTrailSpace (§17.15.3.8) they keep every decoration up to
  // the line's band edge.
  if (hangingLineEndSpacePt > 0) {
    const bandEndPt = lineLeftPt + availableWidthPt;
    for (let index = placements.length - 1; index >= 0; index -= 1) {
      const placement = placements[index];
      if (placement?.kind === 'anchor-host') continue;
      if (placement?.kind !== 'text') break;
      const visible = hangingSpaceVisibleLength(placement.text);
      placements[index] = input.ulTrailSpace === true
        ? withDecorationClippedAt(placement, bandEndPt)
        : withoutHangingSpaceDecoration(placement, visible);
      if (visible > 0) break;
    }
  }
  for (const [placementIndex, { trimPt, fromPt }] of terminalDecorationTrims) {
    const placement = placements[placementIndex];
    if (placement?.kind !== 'text' || !placement.decorations) continue;
    // §17.15.3.8 ulTrailSpace: an underline ending in trailing spaces keeps
    // them, whatever the grid's terminal ink extent.
    if (input.ulTrailSpace === true
      && placement.text.trimEnd().length < placement.text.length) continue;
    const next = placements[placementIndex + 1];
    const decorations = placement.decorations.map((decoration) => {
      if (decoration.kind !== 'underline' || !(decoration.to.xPt > fromPt)) return decoration;
      const continues = (next?.kind === 'text' || next?.kind === 'tab')
        && next.decorations?.some((candidate) =>
          sameContinuousDecoration(decoration, candidate));
      return continues
        ? decoration
        : trimTerminalUnderline(decoration, trimPt);
    });
    placements[placementIndex] = { ...placement, decorations };
  }
  for (let start = 0; start < placements.length;) {
    const first = placements[start];
    if (first?.kind !== 'text' || !first.runBorder) {
      start += 1;
      continue;
    }
    let end = start + 1;
    while (end < placements.length) {
      const candidate = placements[end];
      if (candidate?.kind !== 'text' || !candidate.runBorder) break;
      end += 1;
    }
    const group = placements.slice(start, end) as TextPlacement[];
    const fragments = groupedRunBorderFragments(group.map((placement) => ({
      bounds: placement.bounds,
      trailingSlackPt: placement.ownedTrailingSlackPt ?? 0,
      border: placement.runBorder!,
    })));
    placements[start] = { ...first, runBorderFragments: fragments };
    start = end;
  }
  const overSide = input.underlineOverSide === true;
  coalesceAdjacentDecorations(placements, overSide);
  joinRaisedUnderlines(placements, shiftedUnderlines, { overSide });
  // The slack distribution (with its widening of automatic East Asian gaps)
  // and kashida elongation; natural advances, seams and tab advances excluded.
  const justificationExpansionPt = distributedWidthPt + kashidaAppliedPt;
  return deepFreezePlainData({
    range: line.range,
    bounds: {
      xPt: lineStartPt + alignmentOffsetPt,
      yPt: line.topPt,
      widthPt: drawnWidthPt,
      heightPt: line.advancePt,
    },
    baselinePt: line.baselinePt,
    advancePt: line.advancePt,
    ...(justificationExpansionPt > 1e-9 ? { justificationExpansionPt } : {}),
    placements,
  });
}
