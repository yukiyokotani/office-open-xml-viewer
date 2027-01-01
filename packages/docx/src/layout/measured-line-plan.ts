// Turns the measured lines of a paragraph into planLine inputs and retained lines.
import { rubyCellOf } from '../line-breaker/ruby-cell.js';
import {
  LIBREOFFICE_FONT_LINE_BOX,
  WORD_AT_LEAST_LINE_LEADING_BEFORE,
  WORD_RUBY_LINE_ASCENT,
  wordExactLineBaselineOffsetPt,
  wordInlineObjectExactLineApplies,
  wordInlineObjectExactLineClips,
  wordInlineObjectExactLineHangsFromTop,
  wordInlineObjectExactLineReflectsClipped,
} from './line-compatibility.js';
import { DEFAULT_DOCX_COMPAT_PROFILE, type DocxCompatProfile } from './compat-profile.js';
import { revisionIsOmitted } from './revision-visibility.js';
import {
  specifiedTextLineMetrics,
  specifiedTextParagraphIsHomogeneous,
} from './specified-line-spacing.js';
import { wordCellContentClipEscapesInlinePicture } from './table-compatibility.js';
import type { ParagraphLayoutContext } from '../layout-context.js';
import {
  paragraphCharacterGrid,
  type MeasuredParagraph,
  type ParagraphMeasurementEnvironment,
} from '../paragraph-measure.js';
import type {
  LayoutImageSeg,
  LayoutLine,
  LayoutMathSeg,
  LayoutTabSeg,
  LayoutTextSeg,
} from '../line-layout.js';
import { keepsWordLineBoxes, lineBoxHeight } from '../line-layout.js';
import { LIST_LABEL_PICTURE_INSET_PT } from './text.js';
import { runRules, trackChangeMarkup } from './track-changes.js';
import { segmentsHaveRtl } from '../bidi-line.js';
import { imageResourceKey } from './source-key.js';
import { clampedRuleProbe } from './retained-typography.js';
import type { ParagraphAcquisitionInput, ParagraphShapeRun } from './text.js';
import type { VerticalGlyphMeasurementService } from './measurement-capabilities.js';
import type {
  LineLayout,
  NumberingMarkerShapeInput,
  SourceRef,
  TextPlacement,
  WrapExclusion,
} from './types.js';
import { planLine } from './line-plan.js';
import type {
  MeasuredLinePlanSegment,
  MeasuredTabPlanSegment,
  RetainedInkMetric,
} from './line-plan-input.js';
import {
  fieldDependency,
  logicalTextSegmentLength,
  sourceRunIndex,
  textPlanSegment,
} from './measured-text-segment.js';
import type { RetainedNumberingPlan } from './paragraph-numbering.js';
import { retainPhysicalLines, sealLineCopy } from './paragraph-slice.js';
import { chartResourceKey, runSource, unavailableDrawingId } from './run-drawing.js';

/** The first equation of a line that holds nothing but display equations. */
function displayMathOf({ segments }: Pick<LayoutLine, 'segments'>): LayoutMathSeg | undefined {
  return segments.length > 0 && segments.every((segment) => 'math' in segment && segment.display)
    ? segments[0] as LayoutMathSeg : undefined;
}

/** The run of a shared text sequence that holds the character at `offset`.
 * Lines ask in rising offsets, so the last answer of each sequence is where
 * the next search starts: the work over a paragraph is linear. */
const sequenceMemberCursors = new WeakMap<object, number>();
function sequenceMemberRunIndex(
  sequence: readonly Readonly<{ runIndex: number; start: number; end: number }>[],
  offset: number,
): number | undefined {
  let member = sequenceMemberCursors.get(sequence) ?? 0;
  if ((sequence[member]?.start ?? 0) > offset) member = 0;
  while (member < sequence.length - 1 && sequence[member]!.end <= offset) member += 1;
  sequenceMemberCursors.set(sequence, member);
  return sequence[member]?.runIndex;
}

/** WORD_RUBY_LINE_ASCENT's measured class: a ruby line whose every guide has
 * an authored hpsRaise (the absent-raise reserve is unmeasured). */
function measuredRubyLine(raw: MeasuredParagraph['lines'][number]['layout']): boolean {
  return raw.hasRuby === true && raw.segments.every((segment) => {
    const cell = 'text' in segment ? rubyCellOf(segment) : undefined;
    return !cell || cell.ruby.hpsRaisePt != null;
  });
}

function plannedBaselinePt(
  measuredLine: MeasuredParagraph['lines'][number],
  context: ParagraphLayoutContext,
  libreOfficeLineBoxes = false,
): number {
  const raw = measuredLine.layout;
  // `word-mixed-anchor-visible-line-metrics`
  const visibleAscentPt = raw.visibleAscent ?? raw.ascent;
  // LIBREOFFICE_FONT_LINE_BOX: an unsnapped single or proportional line
  // keeps its text at the line top; every extra space (line gap, a larger
  // intended single line, the proportional multiple) lies below it.
  if (libreOfficeLineBoxes && !context.lineGrid.active
    && (!context.lineSpacing || (context.lineSpacing.rule === 'auto' && context.lineSpacing.value >= 1))) {
    void LIBREOFFICE_FONT_LINE_BOX;
    return measuredLine.topYPt + visibleAscentPt;
  }
  const visibleDescentPt = raw.visibleDescent ?? raw.descent;
  const visibleNaturalPt = visibleAscentPt + visibleDescentPt;
  // Windows Word 16.0 #1885 controls: ruby lines under automatic multiples
  // keep the same top-pinned baseline as text lines (the guide's top is part
  // of the line's natural box, WORD_RUBY_LINE_ASCENT).
  const autoMultiple = context.lineSpacing?.rule === 'auto'
    && (raw.hasRuby !== true || measuredRubyLine(raw))
    && !context.lineGrid.active;
  const compressedAuto = autoMultiple && (context.lineSpacing?.value ?? 1) < 1;
  const centerBoxPt = autoMultiple && !compressedAuto
    ? Math.max(visibleNaturalPt, raw.visibleIntendedSingle ?? raw.intendedSingle)
    : measuredLine.advancePt;
  return measuredLine.topYPt + (centerBoxPt - visibleNaturalPt) / 2 + visibleAscentPt;
}

interface LogicalOccurrenceMap {
  readonly runStarts: readonly number[];
  readonly runLengths: readonly number[];
}

/**
 * One paragraph-local occurrence domain shared by retained ranges and flow
 * events. Text and resolved field/math fallback values use UTF-16 offsets so a
 * TextRange slices the corresponding JavaScript string without conversion.
 * Atomic controls/resources (break, tab, image/chart, shape) consume one unit;
 * a metric-only anchor host consumes zero because it contributes no selectable
 * content. This makes source-run indices an acquisition concern only.
 */
export function logicalOccurrenceMap(
  paragraph: ParagraphAcquisitionInput,
  measured: MeasuredParagraph,
  showTrackedChanges: boolean | undefined,
): LogicalOccurrenceMap {
  const measuredLengths = new Map<number, number>();
  const sequences = new Set<NonNullable<LayoutTextSeg['sourceTextSequence']>>();
  for (const line of measured.lines) {
    for (const segment of line.layout.segments) {
      if (segment.sourceTextSequence) {
        if (!sequences.has(segment.sourceTextSequence)) {
          sequences.add(segment.sourceTextSequence);
          for (const owner of segment.sourceTextSequence) measuredLengths.set(owner.runIndex, owner.end - owner.start);
        }
        continue;
      }
      const runIndex = sourceRunIndex(segment);
      if (runIndex === undefined) continue;
      const length = 'text' in segment
        ? logicalTextSegmentLength(segment)
        : 'math' in segment ? segment.fallbackText.length
          : 'isTab' in segment || 'imagePath' in segment ? 1 : 0;
      measuredLengths.set(runIndex, (measuredLengths.get(runIndex) ?? 0) + length);
    }
  }
  const runLengths = paragraph.runs.map((run, runIndex) => {
    // Canonical sequence offsets cover displayed text only. Falling back to
    // omitted source lengths would shift a later real-format sequence when
    // the preceding visible text is partitioned into different source runs.
    const kind = (run as { revision?: { kind?: string } }).revision?.kind;
    if (revisionIsOmitted(kind, showTrackedChanges)) return 0;
    const measuredLength = measuredLengths.get(runIndex);
    if (measuredLength !== undefined) return measuredLength;
    if (run.type === 'text') return run.text.length;
    if (run.type === 'field') return run.fallbackText.length;
    if (run.type === 'anchorHost') return 0;
    return 1;
  });
  let cursor = 0;
  const runStarts = runLengths.map((length) => {
    const start = cursor;
    cursor += length;
    return start;
  });
  return { runStarts, runLengths };
}

function segmentOccurrenceLength(segment: LayoutTextSeg | LayoutTabSeg | LayoutImageSeg | LayoutMathSeg): number {
  if ('text' in segment) return logicalTextSegmentLength(segment);
  if ('math' in segment) return segment.fallbackText.length;
  return 1;
}

export function planMeasuredLines(
  measured: MeasuredParagraph,
  paragraph: ParagraphAcquisitionInput,
  paragraphXPt: number,
  availableWidthPt: number,
  source: SourceRef,
  paragraphId: string,
  context: ParagraphLayoutContext,
  occurrences: LogicalOccurrenceMap,
  numberingPlan?: RetainedNumberingPlan,
  textService?: import('./text.js').TextLayoutService,
  verticalGlyphMeasurement?: VerticalGlyphMeasurementService,
  flow: Partial<Pick<ParagraphMeasurementEnvironment, 'verticalPageFrame' | 'verticalCJK' | 'pageWritingMode'
    | 'nonHorizontalContainerFlow' | 'showTrackedChanges' | 'revisionAuthorColor'>> = {},
  compat: DocxCompatProfile = DEFAULT_DOCX_COMPAT_PROFILE,
  paragraphMarkShapeInput?: NumberingMarkerShapeInput,
  /** Owner section's counter-turn for upright inline graphics. */
  resourceOrientation?: import('./types.js').UprightResourceOrientation,
  /** `word-section-tblrv-line-strip`: lines reflected across their block band. */
  blockReflectedLines = false,
  underlineOverSide = false,
  /** `word-vertical-section-upright-block-table`: the wrap exclusions the
   * lines were measured against, given only when an upright block table is
   * among them. A strip that flows around such a table keeps the line axis
   * of the strips beside it: it is float-conditioned
   * (WORD_EXACT_LINE_BASELINE) only when another exclusion meets its band. */
  uprightTableWrapExclusions?: readonly WrapExclusion[],
  /** {@link wordAutoMultipleOverhangScope} of the acquisition. */
  wordOverhangScope = false,
  unwrapped = false,
): readonly LineLayout[] {
  const { ulTrailSpace, doNotExpandShiftReturn } = compat;
  const clearOfOtherExclusions = (raw: MeasuredParagraph['lines'][number]['layout']): boolean => {
    if (!uprightTableWrapExclusions || raw.topY === undefined) return false;
    const topPt = raw.topY;
    const bottomPt = topPt + (context.lineSpacing?.rule === 'exact' ? context.lineSpacing.value : raw.height);
    // An exclusion takes part in the strip's window when it meets the
    // strip's band along both axes, as the wrap solver decides
    // (float-wrap.ts lineWindowAtY): one outside the paragraph's inline
    // band narrows nothing. The solver widens a first line's band by its
    // hanging indent (pass-operations.ts placeLineWindow); widen it here by
    // the same amount on both sides, so a drawing inside the hanging region
    // keeps the strip float-conditioned (the origin/main baseline).
    const hangingPt = Math.min(0, context.firstIndentPt);
    const inlineStartPt = paragraphXPt + hangingPt;
    const inlineEndPt = paragraphXPt + availableWidthPt - hangingPt;
    for (const exclusion of uprightTableWrapExclusions) {
      if (exclusion.bandStartInclusive === true) continue;
      const { xPt, yPt, widthPt, heightPt } = exclusion.bounds;
      if (yPt < bottomPt && yPt + heightPt > topPt && xPt < inlineEndPt && xPt + widthPt > inlineStartPt) return false;
    }
    return true;
  };
  const { verticalPageFrame = false, nonHorizontalContainerFlow = false } = flow;
  // WORD_GRID_LINE_CONTENT_FIT_ADMISSION. The admission predicate decides which
  // terminal lines may use the leading.
  // A model source whose grid lines take whole cells (`plainLineBoxes`,
  // LibreOffice: a snapped line's real height is its cell count times the
  // pitch, and the page admits it only when the whole height fits) never
  // lends the grid leading.
  const allowsGridLeadingOverhang = textService?.plainLineBoxes !== true;
  let sourceOffset = 0;
  const consumedByRun = new Map<number, number>();
  const sequenceOwners = new Map<NonNullable<LayoutTextSeg['sourceTextSequence']>, number>();
  const earliestTab = paragraph.tabStops?.reduce<(typeof paragraph.tabStops)[number] | undefined>(
    (earliest, stop) => !earliest || stop.pos < earliest.pos ? stop : earliest,
    undefined,
  );
  // `word-numeric-decimal-tab-inference`
  let decimalAutoTabPt: number | undefined;
  if (earliestTab?.alignment === 'decimal'
    && !measured.lines.some((line) => line.layout.segments.some((segment) => 'isTab' in segment))) {
    const visibleText = measured.lines.flatMap((line) => line.layout.segments.flatMap((segment) =>
      'text' in segment && !segment.metricOnly ? [segment.text] : [])).join('').trim();
    if (visibleText !== '' && /^[+\-(]?[\d., ]+\)?%?$/u.test(visibleText)) {
      decimalAutoTabPt = earliestTab.pos - context.physicalIndentLeftPt;
    }
  }
  // LIBREOFFICE_FONT_LINE_BOX scope (keepsWordLineBoxes).
  const libreOfficeLines = textService?.libreOfficeLineBoxes === true && !verticalPageFrame
    && !keepsWordLineBoxes(paragraph.runs as readonly import('./text.js').ParagraphLayoutRun[]);
  const specifiedParagraph = specifiedTextParagraphIsHomogeneous(paragraph,
    context.lineGrid.active || !compat.specifiedTextLineBoxMode15);
  // WORD_EXACT_LINE_BASELINE covers Word line boxes; a LibreOffice producer's
  // paragraph keeps them only where keepsWordLineBoxes says so. Decided once
  // per paragraph, outside the line loop.
  const exactLineBaselinePt = wordExactLineBaselineOffsetPt(context.lineSpacing);
  // WORD_AUTO_MULTIPLE_LINE_PAGE_FIT scope, per paragraph: an unsnapped
  // automatic multiple above 1 on a root-body Word line box of a horizontal
  // or tbRl section.
  const wordAutoMultipleOverhang = wordOverhangScope
    && textService?.libreOfficeLineBoxes !== true
    && !nonHorizontalContainerFlow
    && (flow.pageWritingMode === 'vertical-rl' || (!verticalPageFrame && flow.verticalCJK !== true))
    && !context.lineGrid.active && context.sectionDocumentGrid !== true
    && context.lineSpacing?.rule === 'auto' && context.lineSpacing.value > 1;
  const exactWordLineBoxes = exactLineBaselinePt !== undefined
    && (textService?.libreOfficeLineBoxes !== true
      || keepsWordLineBoxes(paragraph.runs as readonly import('./text.js').ParagraphLayoutRun[]));
  let mathGroupWidthPt: number | undefined;
  return retainPhysicalLines(measured.lines.map((measuredLine, lineIndex) => {
    const raw = measuredLine.layout;
    // The measured allocation's first-line marker union (paragraph-measure.ts):
    // a taller marker raises the line by its ascent over the text's descent.
    const markerAscentPt = lineIndex === 0 && numberingPlan?.markerText
      ? numberingPlan.lineBox?.ascentPt : undefined;
    const specified = specifiedParagraph
      ? specifiedTextLineMetrics(raw, context, paragraph, compat, verticalPageFrame,
          paragraphMarkShapeInput,
          markerAscentPt === undefined ? undefined : Math.max(markerAscentPt, raw.ascent) + raw.descent,
          nonHorizontalContainerFlow)
      : null;
    // WORD_INLINE_OBJECT_EXACT_LINE: an exact line holding an inline picture,
    // chart or drawing shape keeps the same four-fifths baseline; the object
    // (moved by its run's position) stands on that baseline instead of
    // lowering it, and a DrawingML picture or chart is clipped to the line
    // box. Clipping belongs to the line class, whichever rule (ruby, text or
    // object) selected the baseline.
    // The vertical four-fifths override was measured in mode 15. Outside
    // that scope, retain the line box's own axis (ECMA-376 §17.3.1.33
    // centres text when the exact line is taller than its content).
    const exactTextLine = exactWordLineBoxes && !nonHorizontalContainerFlow
      && (!verticalPageFrame || (flow.verticalCJK === true && compat.verticalExactLineAxisMode15))
      && (!verticalPageFrame || raw.wrapAffected !== true || clearOfOtherExclusions(raw))
      && !raw.segments.some((segment) => 'math' in segment);
    const horizontalExactWordLine = exactTextLine && !verticalPageFrame;
    const exactObjectClass = wordInlineObjectExactLineApplies({
      lineSpacing: context.lineSpacing,
      wrapOrigin: (verticalPageFrame || nonHorizontalContainerFlow ? raw.topY !== undefined : raw.wrapAffected === true)
        && !clearOfOtherExclusions(raw),
      hasInlineObject: raw.segments.some((segment) => 'imagePath' in segment && !segment.anchor
        && (segment.chart === true ? horizontalExactWordLine : segment.inlinePicture === true)),
    });
    // Table cells and text boxes apply their own content clips.
    const exactObjectClips = exactObjectClass && source.story !== 'textbox' && source.path.length === 1;
    // WORD_EXACT_LINE_BASELINE: the baseline or centred vertical axis sits
    // four fifths down an exact line, beside a float too. Fixed lines of
    // a LibreOffice producer (`libreOfficeLineBoxes`) take their own placement
    // (`__lineExtraAbove` below, else the centred box); only their
    // inline-object lines retain WORD_INLINE_OBJECT_EXACT_LINE.
    // A line holding inline math (outside WORD_INLINE_OBJECT_EXACT_LINE's
    // measured class) keeps the rules it had: the object rule when the line
    // also holds a picture or shape, the four-fifths ruby partition of
    // the measured ruby class (WORD_RUBY_LINE_ASCENT, exact 12-30pt, mode 15,
    // no grid, no float), and otherwise the centred box.
    const measuredExactRubyLine = context.lineSpacing?.rule === 'exact'
      && context.lineSpacing.value >= 12 && context.lineSpacing.value <= 30
      && compat.specifiedTextLineBoxMode15 && !context.lineGrid.active
      && raw.topY === undefined && measuredRubyLine(raw);
    const exactBaselinePt = exactTextLine || (!specified && (exactObjectClass || measuredExactRubyLine))
      ? exactLineBaselinePt : undefined;
    // In a vertical section the upright object hangs from the exact line's
    // top instead of standing on its baseline.
    const exactObjectHangs = wordInlineObjectExactLineHangsFromTop(exactObjectClass, verticalPageFrame);
    // WORD_RUBY_LINE_ASCENT: under atLeast a ruby line's added leading falls
    // before the line, which keeps its own descent above the bottom.
    void WORD_RUBY_LINE_ASCENT;
    const atLeastRubyLine = !specified && measuredRubyLine(raw)
      && context.lineSpacing?.rule === 'atLeast'
      && !context.lineGrid.active && raw.topY === undefined;
    // WORD_VERTICAL_LINE_CENTRED_BOX: an off-grid atLeast line of an upright
    // vertical section keeps its centred box at the tail and puts the added
    // minimum before it.
    const atLeastVerticalLine = !specified && context.lineSpacing?.rule === 'atLeast'
      && !context.lineGrid.active
      && raw.segments.some((segment) => 'text' in segment && (segment.verticalRun === true || segment.tateChuYoko === true
      || segment.verticalFrameRun === 'upright'));
    // A model source's fixed or minimum line in LibreOffice's placement
    // (`__lineExtraAbove`; DOCX never sets it): a minimum line puts all extra
    // space above the text, so the baseline sits the text's descent above the
    // line box's bottom; a fixed line puts its baseline four fifths of the
    // way down the line box, whatever the text's own metrics
    // (SwTextFormatter::CalcRealHeight, SvxLineSpaceRule::Fix). A
    // proportional line below 100% is placed as a fixed line of its own
    // shrunk height (SvxInterLineSpaceRule::Prop).
    const extraAboveLine = (paragraph as { readonly __lineExtraAbove?: boolean }).__lineExtraAbove === true
      && (context.lineSpacing?.rule === 'exact' || context.lineSpacing?.rule === 'atLeast'
        || (context.lineSpacing?.rule === 'auto' && context.lineSpacing.value < 1));
    // WORD_AT_LEAST_LINE_LEADING_BEFORE: plannedBaselinePt centres the text in
    // the whole line; half of the space the minimum adds moves it down. A
    // line above its minimum got none: its height may be its mark's cells.
    void WORD_AT_LEAST_LINE_LEADING_BEFORE;
    const atLeastLeadingShiftPt = context.lineSpacing?.rule === 'atLeast'
      && measuredLine.advancePt <= context.lineSpacing.value
      && (!verticalPageFrame || raw.objectGridCellsPt !== undefined)
      && !nonHorizontalContainerFlow && textService?.libreOfficeLineBoxes !== true
      && (raw.wrapAffected !== true || clearOfOtherExclusions(raw))
      ? Math.max(0, measuredLine.advancePt - Math.max(raw.ascent + raw.descent, raw.intendedSingle, raw.objectGridCellsPt ?? 0, lineBoxHeight(
        null, raw.ascent, raw.descent, 1,
        context.lineGrid.active ? { type: 'lines', linePitchPt: context.lineGrid.pitchPt } : undefined,
        raw.hasRuby === true, raw.intendedSingle, raw.eastAsian, raw.gridCountSingle, undefined, undefined, 0, raw.latinGridCountSingle,
      ))) / 2
      : 0;
    const flowBaselinePt = extraAboveLine
      ? context.lineSpacing!.rule === 'exact'
        ? measuredLine.topYPt + context.lineSpacing!.value * 4 / 5
        : context.lineSpacing!.rule === 'auto'
          ? measuredLine.topYPt + measuredLine.advancePt * 4 / 5
          : measuredLine.topYPt + measuredLine.advancePt - (raw.visibleDescent ?? raw.descent)
      : exactBaselinePt !== undefined
      ? measuredLine.topYPt + exactBaselinePt
      : specified
      ? measuredLine.topYPt + specified.baselineOffsetPt
      : atLeastRubyLine || atLeastVerticalLine
          ? measuredLine.topYPt + measuredLine.advancePt - (raw.visibleDescent ?? raw.descent)
          : plannedBaselinePt(measuredLine, context, libreOfficeLines)
            + (blockReflectedLines ? -atLeastLeadingShiftPt : atLeastLeadingShiftPt);
    // WORD_VERTICAL_LINE_CENTRED_BOX: the space an automatic multiple adds
    // after the line and an atLeast minimum adds before it follow the strip
    // order. A tbLrV line is reflected across its band at paint, so its extra
    // space moves to the other logical side to stay in that order.
    const verticalExtraSpacePt = blockReflectedLines && !specified
      && raw.segments.some((segment) => 'text' in segment && (segment.verticalRun === true || segment.tateChuYoko === true
      || segment.verticalFrameRun === 'upright'))
      && !context.lineGrid.active
      && ((context.lineSpacing?.rule === 'auto' && context.lineSpacing.value > 1)
        || context.lineSpacing?.rule === 'atLeast')
      ? Math.max(0, measuredLine.advancePt - Math.max(
        (raw.visibleAscent ?? raw.ascent) + (raw.visibleDescent ?? raw.descent),
        raw.visibleIntendedSingle ?? raw.intendedSingle))
      : 0;
    const baselinePt = flowBaselinePt
      + (context.lineSpacing?.rule === 'atLeast' ? -verticalExtraSpacePt : verticalExtraSpacePt);
    const objectTopOffsetPt = (heightPt: number, positionPt: number | undefined, clipped = false): number => {
      if (!exactObjectHangs) return -heightPt - (positionPt ?? 0);
      const topPt = measuredLine.topYPt - (positionPt ?? 0);
      // A clipped DrawingML picture of a tbLrV line hangs from the mirrored
      // edge: its position is reflected across the strip, not with it.
      return wordInlineObjectExactLineReflectsClipped(clipped, blockReflectedLines)
        ? 2 * measuredLine.topYPt + measuredLine.advancePt - topPt - heightPt - baselinePt
        : topPt - baselinePt;
    };
    let lineStartOffset = Number.POSITIVE_INFINITY;
    let lineEndOffset = sourceOffset;
    const segments: MeasuredLinePlanSegment[] = [];
    // Judged only for a balanced-spacing segment (textPlanSegment).
    let lineMayReorder: boolean | undefined;
    for (const segment of raw.segments) {
      const runIndex = sourceRunIndex(segment);
      const sourceRun = runIndex === undefined ? undefined : paragraph.runs[runIndex];
      const occurrenceLength = segmentOccurrenceLength(segment);
      const sequence = segment.sourceTextSequence;
      const segmentOffset = sequence
        ? (occurrences.runStarts[sequence[0]!.runIndex] ?? sourceOffset) + (segment.sourceTextOffset ?? 0)
        : runIndex === undefined
        ? sourceOffset
        : (occurrences.runStarts[runIndex] ?? sourceOffset) + (consumedByRun.get(runIndex) ?? 0);
      if (runIndex !== undefined && !sequence) {
        consumedByRun.set(runIndex, (consumedByRun.get(runIndex) ?? 0) + occurrenceLength);
      }
      lineStartOffset = Math.min(lineStartOffset, segmentOffset);
      lineEndOffset = Math.max(lineEndOffset, segmentOffset + occurrenceLength);
      if ('isTab' in segment) {
        const tab = segment as LayoutTabSeg;
        const tabRunIndex = sequence ? sequenceMemberRunIndex(sequence, segment.sourceTextOffset ?? 0) : runIndex;
        const leader = tab.leader ?? 'none';
        let leaderShape: MeasuredTabPlanSegment['leaderShape'];
        let underline: MeasuredTabPlanSegment['underline'];
        // The tab's own run paints it: the first run of a text sequence may
        // differ from it in paint (FORMATTING_SEAM_NO_BREAK).
        const tabRun = tabRunIndex === undefined ? sourceRun : paragraph.runs[tabRunIndex];
        const textSource = tabRun?.type === 'text' || tabRun?.type === 'field'
          ? tabRun
          : undefined;
        const richRun = textSource as (typeof textSource & Readonly<{
          fontSlots?: Readonly<{
            direct: import('./text.js').TextFontSlots;
            theme?: import('./text.js').TextFontSlots;
            themePresent?: import('./text.js').TextFontSlotPresence;
          }>;
          colorAuto?: boolean;
          underlineStyle?: string | null;
          underlineColor?: string | null;
        }>) | undefined;
        const shapeTabGlyph = (glyph: string) => {
          if (!textService) throw new Error('Formatted tab acquisition requires TextLayoutService');
          return textService.shape({
            text: glyph,
            fontSizePt: tab.fontSize,
            fonts: richRun?.fontSlots?.direct
              ?? (textSource?.fontFamily ? { ascii: textSource.fontFamily } : {}),
            themeFonts: richRun?.fontSlots?.theme,
            themeFontPresence: richRun?.fontSlots?.themePresent,
            weight: tab.bold ? 700 : 400,
            style: tab.italic ? 'italic' : 'normal',
            measure: true,
          });
        };
        const selectedMetric = (glyph: string): RetainedInkMetric => {
          const shaped = shapeTabGlyph(glyph);
          const span = shaped.spans[0];
          if (!span || shaped.spans.length !== 1 || span.start !== 0 || span.end !== glyph.length) {
            throw new Error('Formatted tab probe requires one selected-face span');
          }
          return {
            ascentPt: span.ascentPt,
            descentPt: span.descentPt,
            ...(span.inkBounds ? { inkBounds: span.inkBounds } : {}),
          };
        };
        const markup = trackChangeMarkup(textSource, flow);
        const rules = runRules(richRun ?? {}, markup,
          markup?.color ?? (textSource?.color ? `#${textSource.color}` : '#000000'));
        if (rules.underline) {
          underline = { base: selectedMetric('M'), ...rules.underline,
            probe: clampedRuleProbe('_', selectedMetric('_'), () => selectedMetric('-'), tab.fontSize) };
        }
        if (leader !== 'none') {
          if (!textService) {
            throw new Error('Tab leader acquisition requires TextLayoutService');
          }
          const glyph = leader === 'hyphen' ? '-'
            : leader === 'underscore' || leader === 'heavy' ? '_'
              : leader === 'middleDot' ? '·' : '.';
          const shape = shapeTabGlyph(glyph);
          const span = shape.spans[0];
          if (!span || !Number.isFinite(shape.advancePt) || shape.advancePt <= 0) {
            throw new Error('Tab leader acquisition produced no shaped glyph advance');
          }
          leaderShape = {
            glyph,
            advancePt: shape.advancePt,
            fontRoute: span.fontRoute,
            fontSizePt: tab.fontSize,
            fontWeight: span.font.weight,
            fontStyle: span.font.style,
            color: markup ? { kind: 'explicit', color: markup.color } : textSource?.color
              ? { kind: 'explicit', color: `#${textSource.color}` }
              : richRun?.colorAuto ? { kind: 'auto' } : { kind: 'default' },
          };
        }
        segments.push({
          kind: 'tab', range: { start: segmentOffset, end: segmentOffset + occurrenceLength },
          // The run that holds the tab character: the owning member of a
          // shared text sequence, else the segment's own run.
          ...(tabRunIndex === undefined ? {} : { sourceRunIndex: tabRunIndex }),
          measuredWidthPt: tab.measuredWidth, leader,
          ...(tab.alignedGapLimit ? { alignedGapLimitPt: tab.alignedGapLimit } : {}),
          fontSizePt: tab.fontSize, bold: tab.bold, italic: tab.italic,
          ...(underline ? { underline } : {}),
          ...(leaderShape ? { leaderShape } : {}),
          ...(tab.lineRelativePosition ? { raisePt: tab.lineRelativePosition } : {}),
        });
      } else if ('imagePath' in segment) {
        const image = segment as LayoutImageSeg;
        if (image.anchor) continue;
        const runIndex = sourceRunIndex(segment);
        const occurrence = runSource(source, runIndex ?? 0);
        // §20.4.2.6: the segment box includes the inline effect extent; the
        // object itself paints at its authored size inside it.
        const [effectLeftPt, effectTopPt] = image.effectExtent ?? [0, 0];
        const [objectWidthPt, objectHeightPt] = image.objectSizePt ?? [image.widthPt, image.heightPt];
        if (image.inlineShape) {
          const leftOffsetPt = (image.inlineOffsetXPt ?? 0) + effectLeftPt;
          // Only a cell paragraph (a nested source path) has a cell clip to escape.
          const ruleEscapesCellClip = source.path.length > 1
            && (sourceRun as Partial<ParagraphShapeRun> | undefined)?.horizontalRule !== undefined;
          segments.push({
            kind: 'inline-drawing',
            range: { start: segmentOffset, end: segmentOffset + occurrenceLength },
            ...(ruleEscapesCellClip ? { escapesCellClip: true as const } : {}),
            drawingId: `${paragraphId}:drawing:${runIndex ?? 0}`,
            sourceRunIndex: runIndex ?? 0,
            measuredWidthPt: image.measuredWidth,
            widthPt: objectWidthPt,
            heightPt: objectHeightPt,
            topOffsetPt: objectTopOffsetPt(image.heightPt, image.positionPt) + effectTopPt + (image.inlineOffsetYPt ?? 0),
            ...(leftOffsetPt ? { leftOffsetPt } : {}),
          });
          sourceOffset = Math.max(sourceOffset, segmentOffset + occurrenceLength);
          continue;
        }
        // A placeholder stands for its picture or chart: every placement
        // decision below is the resource's own; availability only changes
        // what is painted.
        const resourceKind = image.chart ? 'chart' : 'image';
        // A picture list label's box is centred in the natural line (before
        // any proportional extra), the picture inset within it.
        const labelTopPt = image.listLabel === undefined ? undefined
          : measuredLine.topYPt - baselinePt + LIST_LABEL_PICTURE_INSET_PT + (
            Math.max(raw.ascent + raw.descent, raw.intendedSingle ?? 0)
            - image.heightPt - 2 * LIST_LABEL_PICTURE_INSET_PT
          ) / 2;
        // Exact-line clipping (and its tbLrV placement) is decided apart from a
        // rotated picture's own clip to the line.
        const inlineObjectOrigin = (sourceRun as {
          readonly inlineObjectOrigin?: 'drawingml' | 'vmlStaticTextbox';
        } | undefined)?.inlineObjectOrigin;
        // A chart is a DrawingML graphic frame (§21.2.2.27 in wp:inline).
        const exactClipped = exactObjectClips && (image.chart
          ? horizontalExactWordLine : wordInlineObjectExactLineClips(inlineObjectOrigin));
        // Only a cell paragraph (a nested source path) has a cell clip to escape.
        const escapesCellClip = source.path.length > 1 && wordCellContentClipEscapesInlinePicture({
          chart: Boolean(image.chart),
          listLabel: image.listLabel !== undefined,
          inlineObjectOrigin,
        });
        // Charts use the host run's position in the measured exact-line class.
        const topOffsetPt = labelTopPt ?? (image.chart
          ? -image.heightPt - ((horizontalExactWordLine ? image.chartPositionPt : image.positionPt) ?? 0)
          : objectTopOffsetPt(image.heightPt, image.positionPt, exactClipped)) + effectTopPt;
        const clipToLine = exactClipped || (!image.chart && image.clipToLine === true);
        if (image.unavailableResourceKind) {
          segments.push({
            kind: 'unavailable-resource',
            range: { start: segmentOffset, end: segmentOffset + occurrenceLength },
            resourceKind: image.unavailableResourceKind,
            measuredWidthPt: image.measuredWidth,
            widthPt: objectWidthPt,
            heightPt: objectHeightPt,
            topOffsetPt,
            ...(clipToLine ? { clipToLine: true as const } : {}),
            ...(escapesCellClip ? { escapesCellClip: true as const } : {}),
            ...(effectLeftPt ? { leftOffsetPt: effectLeftPt } : {}),
            drawingId: unavailableDrawingId(source, runIndex ?? 0),
            sourceRunIndex: runIndex ?? 0,
          });
          sourceOffset = Math.max(sourceOffset, segmentOffset + occurrenceLength);
          continue;
        }
        const resourceKey = image.chartResourceKey
          ?? (image.chart ? chartResourceKey(occurrence) : imageResourceKey(occurrence, image.imagePath));
        segments.push({
          kind: 'resource', range: { start: segmentOffset, end: segmentOffset + occurrenceLength },
          ...(runIndex === undefined ? {} : { sourceRunIndex: runIndex }),
          resourceKey, resourceKind, measuredWidthPt: image.measuredWidth,
          widthPt: objectWidthPt, heightPt: objectHeightPt,
          topOffsetPt,
          ...(labelTopPt !== undefined ? { leftOffsetPt: LIST_LABEL_PICTURE_INSET_PT }
            : effectLeftPt ? { leftOffsetPt: effectLeftPt } : {}),
          ...(resourceOrientation ? { orientation: resourceOrientation } : {}),
          ...(clipToLine ? { clipToLine: true as const } : {}),
          ...(escapesCellClip ? { escapesCellClip: true as const } : {}),
          ...(!image.chart && image.rotation && image.rotation % 360 !== 0 ? { rotationDeg: image.rotation } : {}),
        });
      } else if ('math' in segment) {
        const math = segment as LayoutMathSeg;
        segments.push({
          kind: 'resource',
          range: { start: segmentOffset, end: segmentOffset + occurrenceLength },
          ...(sourceRunIndex(segment) === undefined
            ? {} : { sourceRunIndex: sourceRunIndex(segment) }),
          resourceKey: math.mathResourceKey, resourceKind: 'math',
          measuredWidthPt: math.measuredWidth, widthPt: math.measuredWidth,
          heightPt: math.mathAscent + math.mathDescent, topOffsetPt: -math.mathAscent,
        });
      } else {
        let sourceRuns: TextPlacement['sourceRuns'];
        if (sequence) {
          const localStart = segment.sourceTextOffset ?? 0;
          const localEnd = localStart + occurrenceLength;
          let index = sequenceOwners.get(sequence) ?? 0;
          while (index < sequence.length && sequence[index]!.end <= localStart) index++;
          sequenceOwners.set(sequence, index);
          const owners: NonNullable<TextPlacement['sourceRuns']>[number][] = [];
          for (; index < sequence.length && sequence[index]!.start < localEnd; index++) {
            const owner = sequence[index]!;
            const original = paragraph.runs[owner.runIndex];
            owners.push({ sourceRunIndex: owner.runIndex,
              range: { start: segmentOffset + Math.max(owner.start, localStart) - localStart,
                end: segmentOffset + Math.min(owner.end, localEnd) - localStart },
              ...(original?.type === 'field' ? { role: 'field-result' as const, dependency: fieldDependency(original) } : {}),
            });
          }
          sourceRuns = owners;
        }
        const textSegment = segment as LayoutTextSeg;
        // WORD_RUBY_ALIGN_PLACEMENT: the guide aligns on its pieces as placed.
        // A cell is whole on its line, so they are the cell's own pieces;
        // no search of the line is needed.
        const rubyPieces = textSegment.ruby ? rubyCellOf(textSegment)?.pieces : undefined;
        segments.push(textPlanSegment(
          textSegment, paragraph, segmentOffset,
          paragraphCharacterGrid(context),
          sourceRun,
          verticalGlyphMeasurement,
          sourceRuns,
          rubyPieces,
          textSegment.balancedRunSpacingAdjusted === true
            && (lineMayReorder ??= context.baseRtl || segmentsHaveRtl(raw.segments)),
          flow,
        ));
      }
      sourceOffset = Math.max(sourceOffset, segmentOffset + occurrenceLength);
    }
    const onlyMath = displayMathOf(raw);
    const mathJc = onlyMath && (onlyMath.jc ?? context.mathDefJc ?? 'centerGroup');
    if (mathJc === 'centerGroup' && measured.lines.length > 1) {
      mathGroupWidthPt ??= Math.max(...measured.lines.map(({ layout }) => (displayMathOf(layout)
        ? layout.segments.reduce((sum, segment) => sum + (segment as LayoutMathSeg).measuredWidth, 0) : 0)));
    }
    const planned = planLine({
      paragraphXPt, availableWidthPt, alignment: paragraph.alignment,
      baseRtl: context.baseRtl, unwrapped,
      // A list label's lines keep the first-line indent through the body's
      // first line (LayoutLine.listLabelFirstIndent).
      isFirstLine: lineIndex === 0 || raw.listLabelFirstIndent === true,
      ...(raw.listLabelShiftPx !== undefined ? { listLabelShiftPt: raw.listLabelShiftPx } : {}),
      ...(raw.lineStartCompressionPx !== undefined ? { lineStartCompressionPt: raw.lineStartCompressionPx } : {}),
      isLastLine: (raw.physicalLineIndex ?? lineIndex)
        === (measured.lines.at(-1)!.layout.physicalLineIndex ?? measured.lines.length - 1),
      stretchLastLine: context.stretchLastLine,
      exactLineSpacing: context.lineSpacing?.rule === 'exact',
      ...(ulTrailSpace ? { ulTrailSpace } : {}),
      ...(doNotExpandShiftReturn ? { doNotExpandShiftReturn } : {}),
      ...(context.endsAtHardBreak ? { endsAtHardBreak: true } : {}),
      ...(underlineOverSide ? { underlineOverSide: true as const } : {}),
      ...(context.runDirectionUnauthored ? { runDirectionUnauthored: true } : {}),
      ...(compat.lineEndJustificationBeforeMode15 ? { lineEndJustificationBeforeMode15: true } : {}),
      ...(compat.justifiesWordSpacesOnly ? { justifiesWordSpacesOnly: true } : {}),
      ...(compat.eastAsianDefaultFont ? { eastAsianDefaultFont: true } : {}),
      ...(paragraph.alignment === 'thaiDistribute' && compat.thaiDistributeProportionalSpread
        && !context.characterGrid.active ? { thaiProportionalSpread: true } : {}),
      ...(context.wordWrap === false ? { wordWrap: false } : {}),
      firstLineIndentPt: raw.withoutFirstIndent ? 0 : context.firstIndentPt,
      ...(lineIndex === 0 && numberingPlan
        ? { numbering: { bodyOffsetPt: raw.numberingFirstLine?.lineStartOffsetPx ?? numberingPlan.bodyOffsetPt } }
        : {}),
      ...(decimalAutoTabPt === undefined ? {} : { decimalAutoTabPt }),
      ...(onlyMath ? {
        displayMathJustification: mathJc,
        ...(mathJc === 'centerGroup' ? { displayMathGroupWidthPt: mathGroupWidthPt } : {}),
      } : {}),
      line: {
        range: {
          start: Number.isFinite(lineStartOffset) ? lineStartOffset : sourceOffset,
          end: lineEndOffset,
        },
        topPt: measuredLine.topYPt,
        baselinePt,
        advancePt: measuredLine.advancePt,
        xOffsetPt: raw.xOffset,
        availableWidthPt: raw.availWidth,
        ...(raw.marginExtension ? { marginExtensionPt: raw.marginExtension } : {}),
        justifiedCompressionPt: raw.justifiedCompressionPx,
        ...(raw.hangingMarkPx !== undefined && context.clipsHangingMark !== true
          ? { hangingMarkPt: raw.hangingMarkPx } : {}),
        gapPlan: raw.gapPlan,
        endsWithBreak: raw.endsWithBreak ?? false,
        segments,
      },
    });
    // WORD_GRID_LINE_CONTENT_FIT_ADMISSION: the line's own box is centred in
    // its §17.6.5 grid allocation, and only that box must fit at a page
    // bottom. An automatic multiple (§17.3.1.33) is part of the allocation,
    // not of the box; an atLeast minimum stays charged, and so do the
    // unmeasured multiples of a positioned line. Reuse the allocator without
    // a grid (no shaping or text remeasurement). The visible-content bottom
    // also bounds the allowance when a separate baseline policy applies.
    const ownSpacing = context.lineSpacing?.rule === 'auto' && !raw.positionAuto && !raw.sharedPosition
      ? null : context.lineSpacing;
    const ownHeightPt = context.lineGrid.active ? lineBoxHeight(
      ownSpacing, raw.ascent, raw.descent, 1, undefined, raw.hasRuby === true,
      raw.intendedSingle, raw.eastAsian, raw.gridCountSingle, undefined,
      raw.positionAuto, raw.inlinePictureTextSingle, raw.latinGridCountSingle,
    ) : measuredLine.advancePt;
    // LIBREOFFICE_PROPORTIONAL_LINE_PAGE_FIT: an unsnapped proportional
    // line of a LibreOffice producer needs only its natural line at a page
    // bottom; the multiple's extra space may hang below it.
    const pageEdgeOverhangPt = !context.lineGrid.active && libreOfficeLines
      && context.lineSpacing?.rule === 'auto' && context.lineSpacing.value > 1
      ? Math.max(0, measuredLine.advancePt - lineBoxHeight(
        null, raw.ascent, raw.descent, 1, undefined, raw.hasRuby === true, raw.intendedSingle,
        raw.eastAsian, raw.gridCountSingle,
      ))
      : 0;
    // WORD_AUTO_MULTIPLE_LINE_PAGE_FIT: a page's last line needs only its
    // single line; the multiple's extra space (below the text, see
    // plannedBaselinePt) may hang. Only lines whose advance is the single
    // line times the multiple (§17.3.1.33): an inline picture's or a
    // uniformly positioned line's allocation is unmeasured here.
    const wordSingleLinePt = wordAutoMultipleOverhang && raw.hasRuby !== true && !raw.sharedPosition
      && !((raw.inlinePictureTextSingle ?? 0) > 0)
      ? lineBoxHeight(null, raw.ascent, raw.descent, 1, undefined, false, raw.intendedSingle)
      : undefined;
    const wordOverhangPt = wordSingleLinePt === undefined ? 0 : Math.max(0, Math.min(
      measuredLine.advancePt - wordSingleLinePt,
      wordSingleLinePt * (context.lineSpacing!.value - 1),
    ));
    const retained = context.lineGrid.active ? sealLineCopy({
      ...planned,
      gridAfterLeadingPt: allowsGridLeadingOverhang ? Math.max(0, Math.min(
        (measuredLine.advancePt - ownHeightPt) / 2,
        measuredLine.topYPt + measuredLine.advancePt
          - baselinePt - (raw.visibleDescent ?? raw.descent),
      )) : 0,
    }, [planned]) : pageEdgeOverhangPt > 0
      ? sealLineCopy({ ...planned, pageEdgeOverhangPt }, [planned])
      : wordOverhangPt > 0
      ? sealLineCopy({
        ...planned, pageEdgeOverhangPt: wordOverhangPt, pageEdgeOverhangNoteFreeBottomOnly: true,
      }, [planned])
      : planned;
    return raw.availWidth !== undefined && (raw.availWidth < availableWidthPt || (raw.xOffset ?? 0) !== 0)
      ? sealLineCopy({ ...retained, wrapBounds: {
          xPt: paragraphXPt + (raw.xOffset ?? 0) + firstLineWrapShiftPt(raw, lineIndex, context),
          yPt: measuredLine.topYPt,
          widthPt: raw.availWidth - firstLineWrapShiftPt(raw, lineIndex, context),
          heightPt: measuredLine.advancePt,
        } }, [retained])
      : retained;
  }), measured.lines.map((line, index) => line.layout.physicalLineIndex ?? index));
}

/** A first line extends its wrap bounds back over a negative first indent,
 * except a numbered first line a float window already moved: its window
 * edge is the resolved start (the marker sits there), so shading stays out
 * of the float's exclusion. */
function firstLineWrapShiftPt(
  raw: Readonly<{ numberingFirstLine?: unknown; withoutFirstIndent?: true }>,
  lineIndex: number,
  context: ParagraphLayoutContext,
): number {
  return lineIndex === 0 && raw.numberingFirstLine === undefined && !raw.withoutFirstIndent ? Math.min(0, context.firstIndentPt) : 0;
}

/** Retain §17.18.84 bar-tab rules for every laid-out line. A bar is measured
 * from the paragraph's logical leading page margin, but never participates in
 * tab advancement. Its zero-width rule is painted as a device hairline. */
export function attachBarTabRules(
  lines: readonly LineLayout[],
  columnXPt: number,
  columnWidthPt: number,
  baseRtl: boolean,
  tabStops: readonly import('../types.js').TabStop[],
): readonly LineLayout[] {
  const bars = tabStops.filter((stop) => stop.alignment === 'bar');
  if (bars.length === 0) return lines;
  return lines.map((line) => ({
    ...line,
    barTabRules: bars.map((bar) => {
      const xPt = baseRtl
        ? columnXPt + columnWidthPt - bar.pos
        : columnXPt + bar.pos;
      return {
        from: { xPt, yPt: line.bounds.yPt },
        to: { xPt, yPt: line.bounds.yPt + line.bounds.heightPt },
        color: '#000000',
        widthPt: 0,
        authoredStyle: 'single',
        style: 'solid' as const,
      };
    }),
  }));
}

function offsetRange(range: import('./types.js').TextRange, delta: number) {
  return { start: range.start + delta, end: range.end + delta };
}

export function rebaseMeasuredLineRanges(
  lines: readonly LineLayout[],
  sourceRangeStart: number,
): readonly LineLayout[] {
  if (!Number.isFinite(sourceRangeStart) || sourceRangeStart < 0) {
    throw new RangeError('Paragraph continuation source range must be finite and non-negative');
  }
  const first = lines[0];
  if (!first) return lines;
  const delta = sourceRangeStart - first.range.start;
  if (delta === 0) return lines;
  return lines.map((line) => ({
    ...line,
    range: offsetRange(line.range, delta),
    placements: line.placements.map((placement) => {
      const range = offsetRange(placement.range, delta);
      if (placement.kind !== 'text') return { ...placement, range };
      return {
        ...placement,
        range,
        ...(placement.sourceRuns ? { sourceRuns: placement.sourceRuns.map(owner => ({
          ...owner, range: offsetRange(owner.range, delta),
        })) } : {}),
        clusters: placement.clusters.map((cluster) => ({
          ...cluster,
          range: offsetRange(cluster.range, delta),
        })),
        paintOps: placement.paintOps.map((operation) => ({
          ...operation,
          range: offsetRange(operation.range, delta),
        })),
      };
    }),
  }));
}
