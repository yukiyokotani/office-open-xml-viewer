import { layoutLimitScaleOf } from './layout/runtime-state.js';
import { closingPairScopeApplies } from './line-breaker/closing-pair-advance.js';
import { segmentsHaveRtl } from './bidi-line.js';
import { specifiedTextLineMetrics, specifiedTextParagraphIsHomogeneous } from './layout/specified-line-spacing.js';
import { uprightResourceOrientation } from './layout/coordinate-space.js';
import {
  establishedParagraphContext,
  paragraphGridRightAdjustmentPt,
  type ParagraphLayoutContext,
} from './layout-context.js';
import {
  buildSegments,
  keepsWordLineBoxes,
  getDefaultFontSize,
  isGridLineRule,
  layoutLines,
  lineBelowBaselinePx,
  lineBoxHeight,
  paragraphMarkLineMetrics,
  type DocGridCtx,
  type LineBoundary,
  type LayoutLine,
  type LayoutImageSeg,
  type LayoutLineBreak,
  type LayoutSeg,
  type LineLayoutEnvironment,
  type WrapLayoutCtx,
  KinsokuTablesUnsafeStop,
} from './line-layout.js';
import type { ParagraphLayoutSource, ParagraphShapeRun, ParagraphImageRun } from './layout/text.js';
import type { WrapOracle } from './layout/float-wrap-oracle.js';
import type { ClearBreakQuery } from './layout/float-wrap.js';
import type { NumberingMarkerShapeInput, UprightResourceOrientation, WritingMode } from './layout/types.js';
import { wordEmptyMarkMinimumStartWidthPx } from './layout/compatibility.js';
import { compatOf } from './layout/compat-profile.js';
import {
  WORD_ANCHOR_LINE_HEIGHT,
  WORD_INLINE_OBJECT_GRID_LINE_ALLOCATION,
  WORD_PICTURE_BULLET_LINE_PARTICIPATION,
  WORD_SPACE_LINE_HEIGHT,
  WORD_TAB_ONLY_LINE_MARK_HEIGHT,
  WORD_TRAILING_BREAK_LINE_HEIGHT,
  wordJustifiedInterwordCompressionApplies,
  wordJustifiedSharesApply,
  wordJustifiedLineFit,
  wordUnmarkedArabicKashidaChargesSourceSpace,
  wordInlineDrawingRunLeadingApplies,
  isInlineDrawingRun,
  wordExactLineBaselineOffsetPt,
  wholeGridExtent,
  wordCharacterSpacingKeepsPunctuationCells,
  wordJustifiedSpaceMaximumNeedsFace,
  wordPunctuationOnDemand,
  wordSnapToCharsCellPt,
  WORD_VML_HORIZONTAL_RULE_GAP_PT,
} from './layout/line-compatibility.js';
import { isLineSpace } from './line-breaker/pass-operations.js';
import { fitsLineWidth } from './line-breaker/fit-search.js';
import { justifiedGapCharacters } from './text-distribute.js';
import { LayoutInvariantError } from './layout/diagnostics.js';
import { FLOAT_OVERLAP_EPS } from './layout/floats.js';
import { WORD_SPACE_BEFORE_BELOW_FLOAT } from './layout/anchor-compatibility.js';
import type { MeasurementTextContext } from './layout/measurement-capabilities.js';

export type { LineLayoutEnvironment } from './line-layout.js';
export { createFloatWrapOracle } from './layout/float-wrap-oracle.js';
export type { WrapOracle } from './layout/float-wrap-oracle.js';

export interface ParagraphMeasurementEnvironment extends LineLayoutEnvironment {
  /** Present only on an environment the engine's own layout run issued
   * (layout/measurement-environment.ts): every input of a paragraph
   * acquisition made with it was then built by the engine (see
   * acquisitionYieldsOwnedPlainData). An opaque identity, never data. */
  readonly engineIssued?: object;
  /** Page width without the left and right margins of the paragraph's
   * section (section-logical), the base of a horizontal rule's `o:hrpct`
   * (WORD_VML_HORIZONTAL_RULE_PERCENT). Absent where no page frame is known;
   * the paragraph's own width then stands in. */
  readonly horizontalRuleReferenceWidthPt?: number;
  /** Recovery windows need source-run cuts independent of field display width. */
  readonly retainSourceRunBoundaries?: boolean;
  readonly documentHasEastAsianText: boolean;
  readonly paragraphMarkShapeInput?: NumberingMarkerShapeInput;
  /** Measured root-body class for effective inline drawing-run leading. */
  readonly inlineObjectRunLeadingAdmitted?: true;
  /** Selected-face text marker box, resolved by retained numbering before line acquisition. */
  /** Ascent (with line gap) of a numbered paragraph's text marker; an empty
   * item's mark line takes part with it (#1884). */
  readonly markOnlyTextMarkerAscentPt?: number;
  /** WrapLayoutCtx.numberingFirstLine for a numbered paragraph's first line. */
  readonly numberingFirstLine?: NonNullable<WrapLayoutCtx['numberingFirstLine']>;
  readonly firstLineNumberingMarkerBox?: Readonly<{
    ascentPt: number; descentPt: number; intendedSinglePt?: number; verticalAscentPt?: number;
  }>;
  /** pt — w:position of the numbering marker (WORD_NUMBERING_MARKER_POSITION). */
  readonly numberingMarkerPositionPt?: number;
  /** Display height of a sized picture-bullet marker, which stands on the
   * paragraph's first baseline (see `markerMetric` in the line breaker). */
  readonly firstLinePictureMarkerHeightPt?: number;
  /** Canonical section writing mode used by retained page geometry. */
  readonly pageWritingMode: WritingMode;
  /** The paragraph is acquired in a section-logical frame that paint rotates
   * into a vertical physical page. This is independent of glyph orientation. */
  readonly verticalPageFrame?: boolean;
  /** Text flows along a turned text box or cell independently of the section. */
  readonly nonHorizontalContainerFlow?: true;
  /** StoryContext.verticalCellPictureTurn. It decides extents only: cell
   * paint (CanvasPaintContext.textBoxVerticalMode) turns the picture itself. */
  readonly verticalCellPictureTurn?: UprightResourceOrientation;
  /** The story is a horizontal box inside a turned box, or turned by its own shape rotation. */
  readonly withinRotatedFrame?: true;
}

export interface TextMeasurer {
  readonly context: MeasurementTextContext;
  readonly fontFamilyClasses: Readonly<Record<string, string>>;
}

export interface ParagraphPlacement {
  readonly startYPt: number;
  readonly paragraphXPt: number;
  readonly availableWidthPt: number;
  readonly maximumYPt: number;
  /** The usable block end of the region the paragraph is placed in (the
   *  body/column end the paginator uses, a story's or text box's content
   *  end), where a clearing break's line search stops (WrapLayoutCtx.pageH).
   *  Absent: unbounded (a table cell, measured in its own frame, grows and
   *  pagination splits its row). Keyed only for a paragraph with a clearing
   *  break, the only one it can change. */
  readonly clearStopYPt?: number;
  readonly suppressSpaceBefore: boolean;
  /** A body paragraph with w:keepLines: which of its lines WORD_KEEP_LINES_PICTURE_STRIPS
   * keeps in one strip: `afterFirst` for the first paragraph of a page or column,
   * else all of them, on a page of the given height. */
  readonly keepsLinesInStrip?: 'afterFirst' | Readonly<{ pageExtentPt?: number }>;
  readonly wrap?: WrapOracle;
  /** DrawingML wrap=none: keep the real alignment band, allow inline overflow. */
  readonly noWrap?: boolean;
  /** With `noWrap`: the widest band the parent container allows. A paragraph
   * that needs more lines when wrapped in a band of this width (its indents,
   * numbering marker and tabs included) is broken in that band instead
   * (WORD_UNWRAPPED_TEXT_BOX_PARENT_CONTAINER). */
  readonly noWrapMaximumWidthPt?: number;
}

export interface MeasuredLine {
  readonly layout: LayoutLine;
  readonly topYPt: number;
  readonly advancePt: number;
}

export interface MeasuredParagraph {
  readonly lineEndSourceRuns?: readonly Readonly<{ runIndex: number; offset: number }>[];
  readonly lines: readonly MeasuredLine[];
  readonly markOnly: boolean;
  /** Grid-only leading below the empty mark's own font/spacing box. */
  readonly markGridAfterLeadingPt?: number;
  /** LIBREOFFICE_PROPORTIONAL_LINE_PAGE_FIT: the empty mark line's
   * proportional extra space below its natural line. */
  readonly markPageEdgeOverhangPt?: number;
  /** WORD_TRAILING_EMPTY_MARK_BASELINE_ADMISSION: an off-grid empty mark's
   * automatic-multiple extra space below its single line, which may hang
   * below the page bottom. */
  readonly markMultipleLeadingPt?: number;
  /** Selected empty-mark wrap gap, retained for measurement-free shading. */
  readonly markWrapBounds?: { readonly xPt: number; readonly yPt: number; readonly widthPt: number; readonly heightPt: number };
  /** An empty numbered item whose marker leading edge a float moved: that
   * edge, logical pt from the leading indent (placeNumberingFirstLine). */
  readonly markNumberingLeadingEdgePt?: number;
  readonly requestedSpaceBeforePt: number;
  readonly requestedSpaceAfterPt: number;
  /** Established paragraph-wide ruby allocation in points, snapped to docGrid
   *  (§17.6.5). §17.3.3.25 defines guide/base placement, not uniform advances.
   *  Zero when the paragraph has no ruby. */
  readonly uniformRubyAdvancePt: number;
  readonly contentStartYPt: number;
  readonly contentEndYPt: number;
  /**
   * ECMA-376 §17.3.1.29 / §17.3.1.33 — the extent (pt) of the LAST line's box that
   * lies below its baseline (descent + half of any auto/atLeast leading). Word's
   * page fit is baseline-based: a line whose baseline sits within the text area may
   * let this below-baseline whitespace extend into the bottom margin. The paginator
   * uses it (for an empty paragraph, whose mark line paints no ink there) so a
   * trailing empty paragraph is not pushed to the next page merely because its
   * invisible mark box grazes past the bottom content edge.
   */
  readonly lastLineBelowBaselinePt: number;
  /** Draw-only baseline of a mark-only line that carries a picture bullet,
   * measured from `contentStartYPt` (see `measureMarkOnly`). */
  readonly markPictureBaselineOffsetPt?: number;
  readonly placement: Readonly<ParagraphPlacement>;
}

/** Project the normalized paragraph policy without losing w:docGrid/@w:type. */
export function paragraphCharacterGrid(
  context: ParagraphLayoutContext,
): DocGridCtx | undefined {
  if (!context.characterGrid.active) return undefined;
  return {
    type: context.characterGrid.kind,
    linePitchPt: null,
    characterPitchPt: context.characterGrid.pitchPt,
    charSpacePt: context.characterGrid.deltaPt,
  };
}

function paragraphGrid(context: ParagraphLayoutContext): DocGridCtx {
  const characterGrid = paragraphCharacterGrid(context);
  return {
    type: characterGrid
      ? characterGrid.type
      : context.lineGrid.active ? 'lines' : null,
    linePitchPt: context.lineGrid.active ? context.lineGrid.pitchPt : null,
    characterPitchPt: context.characterGrid.active ? context.characterGrid.pitchPt : null,
    charSpacePt: context.characterGrid.active ? context.characterGrid.deltaPt : null,
  };
}

/** Allocate a line advance to whole cells of the active document grid. */
function snapParagraphLineToGrid(heightPt: number, grid: DocGridCtx): number {
  if (!isGridLineRule(grid)) return heightPt;
  const pitchPt = grid.linePitchPt!;
  if (pitchPt <= 0) return heightPt;
  return wholeGridExtent(heightPt, pitchPt);
}

/** The item a floating object leaves in the lines of its paragraph. */
function isFloatingAnchor(segment: LayoutSeg): boolean {
  return 'imagePath' in segment ? segment.anchor : 'text' in segment && segment.floatingAnchor === true;
}

function isFloatingObjectRun(run: ParagraphLayoutSource['runs'][number]): boolean {
  return run.type === 'anchorHost' || ('anchorAcquisitionInput' in run && run.anchorAcquisitionInput !== undefined)
    || ((run.type === 'image' || run.type === 'chart') && run.anchor === true)
    || (run.type === 'shape' && run.inline !== true);
}

/** Whether the paragraph's own visible mark ends its last line. The parser
 * splits a body paragraph at a page or column break, and each piece keeps the
 * mark's properties; elsewhere the break stays among the runs, without a line
 * of its own. A hidden mark (§17.3.2.41) ends no line either. */
function paragraphMarkEndsLastLine(
  paragraph: ParagraphLayoutSource & { readonly markVanish?: boolean },
  context: ParagraphLayoutContext,
): boolean {
  if (context.endsAtHardBreak === true || paragraph.markVanish === true) return false;
  for (let index = paragraph.runs.length - 1; index >= 0; index -= 1) {
    const run = paragraph.runs[index]!;
    if (run.type === 'break') return run.breakType === 'line';
    if (isFloatingObjectRun(run)) continue;
    if (run.type !== 'ptab' && !(run.type === 'text' && /^\t*$/u.test(run.text))) return true;
  }
  return true;
}

/** A first line raised by its numbering label. The raised box also counts the
 * grid cells. */
function raisedLine(line: LayoutLine, ascent: number, descent: number): LayoutLine {
  const boxPt = ascent + descent;
  return {
    ...line,
    ascent,
    descent,
    ...(line.latinGridCountSingle ? { latinGridCountSingle: Math.max(line.latinGridCountSingle, boxPt) } : {}),
    ...(line.gridCountSingle === undefined ? {} : { gridCountSingle: Math.max(line.gridCountSingle, boxPt) }),
    visibleAscent: Math.max(line.visibleAscent ?? line.ascent, ascent),
    ...(descent === line.descent ? {} : { visibleDescent: Math.max(line.visibleDescent ?? line.descent, descent) }),
  };
}

export function measureParagraph(
  paragraph: ParagraphLayoutSource,
  context: ParagraphLayoutContext,
  placement: ParagraphPlacement,
  measurer: TextMeasurer,
  environment: ParagraphMeasurementEnvironment,
  continuation?: {
    readonly boundary: LineBoundary;
    readonly uniformRubyAdvancePt?: number;
  },
): MeasuredParagraph {
  const grid = paragraphGrid(context);
  if (context.characterGrid.cellsFillWidth && !placement.noWrap && grid.characterPitchPt) {
    grid.characterPitchPt = wordSnapToCharsCellPt(placement.availableWidthPt, grid.characterPitchPt);
  }
  const compat = compatOf(environment);
  const rightGridAdjustmentPt = paragraphGridRightAdjustmentPt(
    context,
    placement.availableWidthPt,
  );
  const paragraphWidthPt = Math.max(
    1,
    placement.availableWidthPt
      - context.physicalIndentLeftPt
      - context.physicalIndentRightPt
      - rightGridAdjustmentPt,
  );
  const paragraphXPt = placement.paragraphXPt + context.physicalIndentLeftPt;
  // WORD_HIDDEN_ANCHOR_PARAGRAPH_JOINS_NEXT (decided by parser-model on the
  // paragraph's siblings): a hidden paragraph holding only floating drawings
  // joins the next paragraph and owns no spacing or line of its own.
  const uprightVerticalLine = environment.verticalCJK === true && !environment.nonHorizontalContainerFlow;
  const verticalLine = environment.verticalCJK === true || environment.verticalFrameLines !== undefined;
  const joinsNext = (paragraph as Readonly<{ joinsNextParagraph?: boolean }>).joinsNextParagraph === true;
  const requestedSpaceBeforePt = joinsNext ? 0 : context.spaceBeforePt;
  const requestedSpaceAfterPt = joinsNext ? 0 : context.spaceAfterPt;
  const recordedPlacement = Object.freeze({ ...placement });
  const fontFamilyClasses = measurer.fontFamilyClasses as Record<string, string>;
  // The `w:useFELayout` compatibility projection applies the Far East docGrid
  // allocation to an otherwise content-less paragraph mark as well as to its
  // text lines. This matters when the mark's design height crosses a grid-cell
  // boundary: a 16pt East Asian mark on an 18pt grid occupies two cells even
  // when the document contains no literal CJK code point.
  // Keep that compatibility projection inside the active line grid. Part 4
  // §14.8.3.50 does not select an East Asian font for an otherwise Latin mark,
  // and WORD_EMPTY_MARK_ASCII_FACE measures the empty mark with its ascii face
  // whatever its hint (paragraphMarkLineMetrics).
  // Windows Word controls with useFELayout and no grid retain the Latin
  // single-line box (Times New Roman 10pt footnote separators; Ubuntu 12pt
  // body marks and footnote/endnote separators),
  // including when the inherited East Asian font slot names a different face.
  const markUsesEastAsianGrid = environment.documentHasEastAsianText === true
    || (compat.useFeLayout && context.lineGrid.active);
  // WORD_PICTURE_BULLET_LINE_PARTICIPATION: a picture bullet stands on its
  // paragraph's first baseline and takes part in that line's box, except
  // under exact spacing, whose box and baseline it leaves unchanged (the
  // picture then overflows above the line).
  void WORD_PICTURE_BULLET_LINE_PARTICIPATION;
  const pictureMarkerHeight = context.lineSpacing?.rule === 'exact' && context.lineSpacing.value > 0
    ? undefined : environment.firstLinePictureMarkerHeightPt;
  // The metric segment's height. It is prepended in every measurement of the
  // paragraph, continuations included, so that line boundaries index the same
  // segment array; a continuation starts past it and never admits it.
  const pictureMarkerSegmentHeightPt = pictureMarkerHeight !== undefined
    && Number.isFinite(pictureMarkerHeight) && pictureMarkerHeight > 0
    ? pictureMarkerHeight : undefined;
  const firstLinePictureMarkerHeightPt = continuation ? undefined : pictureMarkerSegmentHeightPt;

  let cursorPt = placement.startYPt
    + (placement.suppressSpaceBefore ? 0 : requestedSpaceBeforePt);
  if (placement.wrap) {
    // §20.4.2.20 / §17.6.4 column scope: pass this paragraph's COLUMN band
    // (placement.paragraphXPt / availableWidthPt = colX()/colW()), NOT the
    // indented text band, so measure agrees bit-for-bit with the paint pass,
    // which scopes the same skip against state.contentX/contentW (the column
    // band). A topAndBottom float anchored in another newspaper column is
    // filtered out in both passes.
    cursorPt = placement.wrap.skipTopAndBottomBands({
      yPt: cursorPt,
      columnXPt: placement.paragraphXPt,
      columnWidthPt: placement.availableWidthPt,
    });
  }

  // WORD_SPACE_BEFORE_BELOW_FLOAT: a first line that floats moved down takes
  // the paragraph with it, so the paragraph is measured again from where that
  // line came to be. Every restart lies below the float that caused it, so
  // the restarts end with the floats below the paragraph.
  void WORD_SPACE_BEFORE_BELOW_FLOAT;
  const spaceBeforeFollowsFloat = compat.spaceBeforeFollowsFloatPush && placement.wrap !== undefined
    && !continuation && !placement.suppressSpaceBefore && requestedSpaceBeforePt > 0;
  const naturalFirstLineTopPt = placement.startYPt + requestedSpaceBeforePt;
  const restartedAt = (startYPt: number): MeasuredParagraph => ({
    ...measureParagraph(paragraph, context, { ...placement, startYPt }, measurer, environment, continuation),
    placement: recordedPlacement,
  });

  // Windows Word 16.0 #1884 controls (Arial 10pt / Times New Roman 12pt
  // marks; 6-20pt Symbol bullets and Arial numbers; exact 12/18/30, atLeast
  // 18/30/60, auto 1/1.5/2): an empty item's text marker joins its mark line
  // like a picture bullet (max of the two ascents over the mark's descent,
  // then the line rule). The baseline sits four fifths down an exact line,
  // the mark's descent above the bottom of an atLeast line, and at the union
  // ascent of an automatic line, whose added leading falls below it.
  // The controls are compatibility mode 15 without a grid; other classes keep
  // their path. An exact line's advance and baseline do not depend on the
  // marker (WORD_EXACT_LINE_BASELINE).
  const lineSpacing = context.lineSpacing;
  const exactMarkBaselinePt = lineSpacing?.rule === 'exact'
    && environment.verticalPageFrame !== true && !environment.nonHorizontalContainerFlow
    && (environment.layoutServices?.text.libreOfficeLineBoxes !== true || keepsWordLineBoxes(paragraph.runs))
    ? wordExactLineBaselineOffsetPt(lineSpacing) : undefined;
  // WORD_NUMBERING_MARKER_POSITION: the marker stands at its own w:position.
  const markerPositionPt = environment.numberingMarkerPositionPt ?? 0;
  const markPositionPt = verticalLine ? 0 : environment.paragraphMarkShapeInput?.positionPt ?? 0;
  const textMarkerAscentPt = !continuation && firstLinePictureMarkerHeightPt === undefined
    && (compat.specifiedTextLineBoxMode15 || markerPositionPt !== markPositionPt)
    && !context.lineGrid.active && !context.hasRuby
    // Outside the horizontal rule the earlier numbered-mark controls cover 12–30pt.
    && !(exactMarkBaselinePt === undefined && lineSpacing?.rule === 'exact'
      && (lineSpacing.value < 12 || lineSpacing.value > 30))
    && environment.markOnlyTextMarkerAscentPt !== undefined
    // As if the mark, whose position then moves both, were not moved; the
    // ascent of a picture below likewise.
    ? environment.markOnlyTextMarkerAscentPt + markerPositionPt - markPositionPt : undefined;
  const textMarkerMarkBelowBaselinePt = (advancePt: number, ascentPt: number, descentPt: number) => {
    const spacing = context.lineSpacing;
    if (spacing?.rule === 'exact' && spacing.value > 0) return advancePt / 5;
    if (spacing?.rule === 'atLeast') return Math.min(advancePt, descentPt);
    return Math.max(0, advancePt - ascentPt);
  };
  const markPictureAscentPt = firstLinePictureMarkerHeightPt === undefined
    ? undefined : firstLinePictureMarkerHeightPt - markPositionPt;
  // Beside drawings the gap alone decides (WORD_SQUARE_WRAP_GAP).
  const markStartWidthPt = placement.wrap?.statesLeastGaps === true
    ? 0 : wordEmptyMarkMinimumStartWidthPx(getDefaultFontSize(paragraph), 1);
  // `emptyMark`: the paragraph has no content at all. A mark line that only
  // carries wrap-float anchors is not an empty paragraph mark.
  const markLineMetrics = (emptyMark: boolean, minimumAscentPt: number) => paragraphMarkLineMetrics(
    paragraph,
    1,
    grid,
    context.hasRuby,
    markUsesEastAsianGrid,
    measurer.context,
    fontFamilyClasses,
    context.lineSpacing,
    environment.resolvedLocalFonts,
    environment.layoutServices?.text,
    environment.paragraphMarkShapeInput,
    compat.useFeLayout,
    minimumAscentPt,
    emptyMark,
    verticalLine,
    markPositionPt,
  );
  const measureMarkOnly = (emptyMark: boolean): MeasuredParagraph => {
    let markTopPt = cursorPt;
    const markMetrics = markLineMetrics(emptyMark, markPictureAscentPt ?? textMarkerAscentPt ?? 0);
    const markAdvancePt = joinsNext && !emptyMark ? 0 : markMetrics.advancePx;
    let markWrapBounds: MeasuredParagraph['markWrapBounds'];
    let markNumberingLeadingEdgePt: number | undefined;
    if (placement.wrap) {
      const columnBand = { columnXPt: placement.paragraphXPt, columnWidthPt: placement.availableWidthPt };
      // The mark's indents do not narrow the gap that has to hold it.
      const gapTopPt = markStartWidthPt > 0 && paragraphWidthPt < placement.availableWidthPt
        ? placement.wrap.lineWindow({
            topYPt: markTopPt, minimumStartWidthPt: markStartWidthPt, squareMinimumStartWidthPt: markStartWidthPt,
            probeHeightPt: markAdvancePt,
            paragraphXPt: placement.paragraphXPt, maximumWidthPt: placement.availableWidthPt, ...columnBand,
          }).topYPt
        : undefined;
      const leastWidthPt = gapTopPt === undefined ? markStartWidthPt : Math.min(markStartWidthPt, 2 * FLOAT_OVERLAP_EPS);
      const window = placement.wrap.lineWindow({
        topYPt: gapTopPt ?? markTopPt,
        minimumStartWidthPt: leastWidthPt,
        squareMinimumStartWidthPt: leastWidthPt,
        probeHeightPt: markAdvancePt,
        paragraphXPt,
        maximumWidthPt: paragraphWidthPt,
        // §20.4.2.20 / §17.6.4 column scope: the topAndBottom gate sees the raw
        // COLUMN band, not the indented mark band above.
        ...columnBand,
        ...((paragraph as { readonly __indentsFromFloats?: boolean }).__indentsFromFloats === true
          ? { indentsFromFloats: true } : {}),
      });
      if (spaceBeforeFollowsFloat && window.topYPt > naturalFirstLineTopPt + FLOAT_OVERLAP_EPS) return restartedAt(window.topYPt);
      markTopPt = window.topYPt;
      const numbering = environment.numberingFirstLine;
      if (numbering && !continuation) {
        // The marker hosts on this mark line exactly as on a first text line
        // (placeNumberingFirstLine): query the band widened by the authored
        // hanging indent and place the marker at the moved leading edge.
        const authored = numbering.authoredFirstIndentPx;
        const hanging = Math.min(0, authored);
        const band = placement.wrap.lineWindow({
          topYPt: markTopPt, minimumStartWidthPt: 0, squareMinimumStartWidthPt: 0,
          sweepHints: { stopYPt: markTopPt },
          probeHeightPt: markAdvancePt,
          paragraphXPt: paragraphXPt + (context.baseRtl ? 0 : hanging),
          maximumWidthPt: paragraphWidthPt - hanging,
          columnXPt: placement.paragraphXPt, columnWidthPt: placement.availableWidthPt,
        });
        const windowEdge = context.baseRtl
          ? paragraphWidthPt - (band.xOffsetPt + band.maximumWidthPt)
          : hanging + band.xOffsetPt;
        const leadingEdge = Math.max(Math.max(0, windowEdge) + authored, windowEdge);
        if (band.topYPt === markTopPt && leadingEdge > authored) markNumberingLeadingEdgePt = leadingEdge;
      }
      if (window.xOffsetPt !== 0 || window.maximumWidthPt !== paragraphWidthPt) {
        markWrapBounds = { xPt: paragraphXPt + window.xOffsetPt, yPt: markTopPt,
          widthPt: window.maximumWidthPt, heightPt: markAdvancePt };
      }
    }
    // WORD_PICTURE_BULLET_LINE_PARTICIPATION: a picture bullet on an empty
    // item stands on the mark line's baseline, which an automatic multiple
    // pins to the top of its box like a text line's
    // (WORD_AUTO_MULTIPLE_BASELINE_PIN). This is draw-only; pagination keeps
    // the centred trailing-mark metric below.
    const markPictureBaselineOffsetPt = firstLinePictureMarkerHeightPt !== undefined
      && lineSpacing?.rule === 'auto' && lineSpacing.value > 1
      && !context.hasRuby && !context.lineGrid.active
      ? (Math.max(markMetrics.ascentPx + markMetrics.descentPx, markMetrics.intendedSinglePx)
        - markMetrics.ascentPx - markMetrics.descentPx) / 2 + markMetrics.ascentPx
      : undefined;
    return {
      ...(markWrapBounds ? { markWrapBounds } : {}),
      ...(markNumberingLeadingEdgePt === undefined ? {} : { markNumberingLeadingEdgePt }),
      ...(markPictureBaselineOffsetPt === undefined ? {} : { markPictureBaselineOffsetPt }),
      lines: [],
      markOnly: true,
      requestedSpaceBeforePt,
      requestedSpaceAfterPt,
      uniformRubyAdvancePt: 0,
      contentStartYPt: markTopPt,
      contentEndYPt: markTopPt + markAdvancePt,
      // WORD_EXACT_LINE_BASELINE: an exact mark line keeps four fifths too.
      lastLineBelowBaselinePt: exactMarkBaselinePt !== undefined
        ? markAdvancePt - exactMarkBaselinePt
        : textMarkerAscentPt === undefined
        ? lineBelowBaselinePx(markAdvancePt, markMetrics.ascentPx, markMetrics.descentPx)
        : textMarkerMarkBelowBaselinePt(markAdvancePt, markMetrics.ascentPx, markMetrics.descentPx),
      markGridAfterLeadingPt: markMetrics.gridAfterLeadingPx,
      ...(environment.layoutServices?.text.libreOfficeLineBoxes === true && !context.lineGrid.active
        && environment.verticalPageFrame !== true && !keepsWordLineBoxes(paragraph.runs)
        && context.lineSpacing?.rule === 'auto' && context.lineSpacing.value > 1
        ? { markPageEdgeOverhangPt: Math.max(0, markAdvancePt - Math.max(
          markMetrics.ascentPx + markMetrics.descentPx, markMetrics.intendedSinglePx)) }
        : {}),
      // WORD_TRAILING_EMPTY_MARK_BASELINE_ADMISSION: an automatic multiple's
      // extra space below the mark's single line, off the grid.
      ...(environment.layoutServices?.text.libreOfficeLineBoxes !== true && !context.lineGrid.active
        && context.lineSpacing?.rule === 'auto' && context.lineSpacing.value > 1
        ? { markMultipleLeadingPt: Math.max(0, markAdvancePt - Math.max(
          markMetrics.ascentPx + markMetrics.descentPx, markMetrics.intendedSinglePx)) }
        : {}),
      placement: recordedPlacement,
    };
  };

  const segments = buildSegments(paragraph.runs, {
    ...environment,
    closingPairAdvanceAdmitted: closingPairScopeApplies(paragraph, context),
    paragraphHasRuby: context.hasRuby,
    koreanWords: compatOf(environment).keepsKoreanWords && context.wordWrap !== false,
    ...(context.wordWrap === false ? { wordWrapOff: true } : {}),
    ...(paragraph.defaultFontSize !== undefined ? { paragraphRun: {
      fontSize: paragraph.defaultFontSize,
      fontFamily: paragraph.defaultFontFamily ?? null,
      fontFamilyEastAsia: paragraph.defaultFontFamilyEastAsia ?? undefined,
    } } : {}),
    characterSpacingKeepsPunctuationCells:
      wordCharacterSpacingKeepsPunctuationCells(compatOf(environment), paragraph.alignment),
    punctuationCompressionOnDemand: wordPunctuationOnDemand(
      { ...environment, compat: compatOf(environment) },
      paragraph.alignment,
      context.characterGrid.active && context.characterGrid.kind === 'snapToChars',
    ),
    ...(wordJustifiedSpaceMaximumNeedsFace(compatOf(environment), paragraph.alignment)
      ? { justifiedSpaceMaximumNeedsFace: true } : {}),
    ...(context.topLinePunct === true ? { topLinePunct: true } : {}),
    uprightResourceOrientation: environment.verticalCellPictureTurn
      ?? uprightResourceOrientation(environment.verticalPageFrame, environment.pageWritingMode),
    lineSpacing: context.lineSpacing,
    lineGridActive: context.lineGrid.active,
    characterGridActive: context.characterGrid.active,
    ...(context.characterGrid.active && context.characterGrid.kind === 'linesAndChars'
      && context.characterGrid.deltaPt !== null
      ? { linesAndCharsDeltaPt: context.characterGrid.deltaPt } : {}),
    paragraphRtl: context.baseRtl,
    autoSpaceDE: paragraph.autoSpaceDE,
    autoSpaceDN: paragraph.autoSpaceDN,
    kinsoku: context.kinsoku,
  });
  if (segments.length === 0) return measureMarkOnly(true);
  // WORD_TAB_ONLY_LINE_MARK_HEIGHT was not measured on a line that a page or
  // column break ends: its tabs keep their em boxes, beside anchors too.
  const markEndsLastLine = !context.hasRuby && paragraphMarkEndsLastLine(paragraph, context);
  if (!markEndsLastLine) {
    for (let index = segments.length - 1; index >= 0; index -= 1) {
      const segment = segments[index]!;
      if (isFloatingAnchor(segment)) continue;
      if (!('isTab' in segment)) break;
      delete segment.runCharacter;
    }
  }
  if (segments.some((segment) => horizontalRuleOf(paragraph, segment) !== undefined)) {
    expandHorizontalRuleLines(segments, paragraph, {
      continuation: continuation !== undefined,
      paragraphWidthPt,
      firstIndentPt: context.firstIndentPt,
      referenceWidthPt: environment.horizontalRuleReferenceWidthPt === undefined
        ? paragraphWidthPt
        : Math.max(0, environment.horizontalRuleReferenceWidthPt
          - context.physicalIndentLeftPt - context.physicalIndentRightPt),
      // WORD_VML_HORIZONTAL_RULE_LINE_BOX: a specified line height ignores the font.
      runLinePx: context.lineSpacing != null && context.lineSpacing.rule !== 'auto' ? undefined
        : (font) => paragraphMarkLineMetrics(paragraph, 1, undefined, false, markUsesEastAsianGrid,
          measurer.context, fontFamilyClasses, null, environment.resolvedLocalFonts,
          environment.layoutServices?.text, font).advancePx,
    });
  }
  const pictureMarkerHeightPt = firstLinePictureMarkerHeightPt;
  if (pictureMarkerSegmentHeightPt !== undefined) {
    // WORD_PICTURE_BULLET_LINE_PARTICIPATION: a picture bullet takes part in
    // its first line like an inline picture of that height standing on the
    // baseline (automatic multiples add the text's own leading only, atLeast
    // keeps the larger box, ruby forms one union with it). A metric-only
    // segment carries that height into the line breaker's
    // inline-picture accounting without taking width, a break opportunity or
    // paint; the marker itself is painted separately.
    segments.unshift({
      imagePath: '', mimeType: '', widthPt: 0, heightPt: pictureMarkerSegmentHeightPt,
      inlinePicture: true, markerMetric: true,
      anchor: false, anchorXPt: 0, anchorYPt: 0, anchorXFromMargin: false, anchorYFromPara: false,
    } as LayoutImageSeg);
  }

  if (context.lineSpacing?.rule === 'auto'
    && context.lineSpacing.value > 1
    && segments.some((segment) => 'imagePath' in segment && segment.inlinePicture === true)) {
    // §17.7.2 resolves the outer drawing run before layout. Controlled Word
    // auto-1.5 body lines select its effective paragraph style/direct rPr,
    // independently of direct paragraph-mark formatting. Text-box content is
    // a separate story. Preserve the existing document-script/slot selection;
    // changing that policy would change East Asian fallback allocation.
    // Caller-built public objects without private acquisition facts retain
    // the paragraph-mark fallback.
    const useRunFont = environment.inlineObjectRunLeadingAdmitted === true
      && wordInlineDrawingRunLeadingApplies(compat, paragraph)
      && environment.pageWritingMode === 'horizontal-tb'
      && environment.verticalCJK !== true && environment.verticalPageFrame !== true
      && !context.lineGrid.active && !context.characterGrid.active && !context.baseRtl;
    let fallbackSinglePx: number | undefined;
    for (const segment of segments) {
      if (!('imagePath' in segment) || segment.inlinePicture !== true) continue;
      const run = segment.sourceRunIndex === undefined
        ? undefined : paragraph.runs[segment.sourceRunIndex];
      const objectRun = run && (run.type === 'shape' || run.type === 'image' || run.type === 'unavailableDrawing')
        ? run as Pick<ParagraphShapeRun | ParagraphImageRun, 'inlineObjectShapeInput'>
        : undefined;
      const shapeInput = useRunFont ? objectRun?.inlineObjectShapeInput : undefined;
      const measureSingle = () => paragraphMarkLineMetrics(
        paragraph, 1, undefined, false, markUsesEastAsianGrid,
        measurer.context, fontFamilyClasses, null, environment.resolvedLocalFonts,
        environment.layoutServices?.text, shapeInput ?? environment.paragraphMarkShapeInput,
      ).advancePx;
      segment.paragraphMarkSinglePx = shapeInput
        ? measureSingle() : (fallbackSinglePx ??= measureSingle());
    }
  }

  // WORD_INLINE_PICTURE_AUTO_LEADING owns this source-provenance minimum.
  // An automatic multiple adds its leading (above) to a line of this height.
  // ECMA-376 §17.3.1.33: a line height never specified in the style hierarchy
  // sizes each line automatically from its contents, the same allocation as
  // authored auto single spacing, so both take this minimum.
  if ((context.lineSpacing == null
    || (context.lineSpacing.rule === 'auto' && context.lineSpacing.value >= 1))
    && environment.inlineObjectRunLeadingAdmitted === true
    && compat.inlinePictureAutoLeading && !paragraph.numbering && !paragraph.framePr
    && environment.pageWritingMode === 'horizontal-tb'
    && environment.verticalCJK !== true && environment.verticalPageFrame !== true
    && !context.lineGrid.active && !context.characterGrid.active && !context.baseRtl
    && !context.hasRuby) {
    const boxOnly = paragraph.runs.every(isInlineDrawingRun);
    for (const segment of segments) {
      if (!('imagePath' in segment) || !segment.inlinePicture || segment.sourceRunIndex === undefined) continue;
      const sourceRun = paragraph.runs[segment.sourceRunIndex];
      // An inline picture placeholder carries its picture's facts.
      const run = sourceRun as Pick<ParagraphShapeRun | ParagraphImageRun, 'type' | 'inlineObjectShapeInput'
        | 'inlineObjectOrigin'> | { readonly type: 'unavailableDrawing'; readonly inlineObjectShapeInput?:
        NumberingMarkerShapeInput; readonly inlineObjectOrigin?: 'drawingml' } | undefined;
      if (!run || (run.type !== 'shape' && run.type !== 'image' && run.type !== 'unavailableDrawing')
        || !run.inlineObjectShapeInput) continue;
      if (run.inlineObjectOrigin !== 'drawingml' && !(run.inlineObjectOrigin === 'vmlStaticTextbox' && boxOnly)) continue;
      const minimum = paragraphMarkLineMetrics(paragraph, 1, undefined, false, markUsesEastAsianGrid,
        measurer.context, fontFamilyClasses, null, environment.resolvedLocalFonts,
        environment.layoutServices?.text, run.inlineObjectShapeInput).advancePx;
      if (run.inlineObjectOrigin === 'drawingml') segment.objectRunBaselineMinimumPx = minimum;
      else segment.objectRunAdvanceMinimumPx = minimum;
    }
  }

  // Library policy retains the established paragraph-wide ruby reserve
  // (§17.3.3.25 describes the guide above the base; §17.6.5 supplies grid cells).
  // Resolve the complete physical unions before querying floats: a per-fragment
  // reserve cannot determine either a probe band or the next physical origin.
  const specifiedParagraph = specifiedTextParagraphIsHomogeneous(paragraph,
    context.lineGrid.active || !compat.specifiedTextLineBoxMode15);
  /** WORD_TAB_ONLY_LINE_MARK_HEIGHT, WORD_SPACE_LINE_HEIGHT, WORD_ANCHOR_LINE_HEIGHT: the
   * paragraph's last line, holding only tabs, spaces and floating objects' anchors in
   * every fragment a float splits it into, is as high as an empty paragraph's
   * mark line, and so is the empty line after a final manual break
   * (WORD_TRAILING_BREAK_LINE_HEIGHT). Resolved on the lines of each breaker pass, so that float
   * probes, allocation and placement read the same line. A ruby paragraph
   * keeps its uniform allocation (word-ruby-paragraph-uniform-line-advance),
   * and a line that the mark does not end the box of its tabs or anchors. */
  const resolveMarkLine = (lines: LayoutLine[]): LayoutLine[] => {
    const last = lines.at(-1);
    if (!last || !markEndsLastLine || last.endsWithBreak === true
      || last.consumedEnd?.segIndex !== segments.length) return lines;
    let start = lines.length - 1;
    while (start > 0 && last.physicalLineIndex !== undefined
      && lines[start - 1]!.physicalLineIndex === last.physicalLineIndex) start -= 1;
    const fragments = lines.slice(start);
    const openedByBreak = start > 0 ? lines[start - 1]!.endsWithBreak === true
      : continuation?.boundary?.trailingEmptyLine === true;
    if ((!openedByBreak && fragments.every((line) => line.segments.length === 0))
      || !fragments.every((line) => line.segments.every((segment) => segment.listLabel === undefined
        && ('isTab' in segment || isFloatingAnchor(segment) || ('text' in segment && isLineSpace(segment)))))
      || (environment.layoutServices?.text.libreOfficeLineBoxes === true && !keepsWordLineBoxes(paragraph.runs))) {
      return lines;
    }
    void WORD_TAB_ONLY_LINE_MARK_HEIGHT;
    void WORD_SPACE_LINE_HEIGHT;
    void WORD_ANCHOR_LINE_HEIGHT;
    void WORD_TRAILING_BREAK_LINE_HEIGHT;
    const mark = markLineMetrics(true, start === 0 ? markPictureAscentPt ?? 0 : 0);
    return [...lines.slice(0, start), ...fragments.map((line): LayoutLine => ({
      ...line,
      ascent: mark.ascentPx, descent: mark.descentPx, intendedSingle: mark.intendedSinglePx,
      visibleAscent: mark.ascentPx, visibleDescent: mark.descentPx, visibleIntendedSingle: mark.intendedSinglePx,
      markAdvance: mark.advancePx,
    }))];
  };
  const allocateLines = (lines: readonly LayoutLine[]) => {
    // `word-ruby-paragraph-uniform-line-advance`
    let uniformRubyAdvancePt = context.hasRuby
      ? snapParagraphLineToGrid(
          lines.reduce((heightPt, line) => Math.max(heightPt, lineBoxHeight(
            context.lineSpacing,
            line.ascent,
            line.descent,
            1,
            grid,
            true,
            line.intendedSingle,
            context.hasEastAsianText,
          )), 0),
          grid,
        )
      : 0;
    if (context.hasRuby && continuation?.uniformRubyAdvancePt !== undefined) {
      uniformRubyAdvancePt = Math.max(
        uniformRubyAdvancePt,
        continuation.uniformRubyAdvancePt,
      );
    }
    const allocations: { layout: LayoutLine; advancePt: number }[] = [];
    // A float can split the first physical line into fragments; the metric
    // segment joins only the fragment that holds it. Every fragment of that
    // physical line shares the bullet's ascent so that they resolve one advance.
    const markerFragment = pictureMarkerHeightPt === undefined ? undefined : lines[0];
    const holdsPictureMarker = (line: LayoutLine, lineIndex: number): boolean =>
      markerFragment !== undefined && (lineIndex === 0
        || (markerFragment.physicalLineIndex !== undefined
          && line.physicalLineIndex === markerFragment.physicalLineIndex));
    for (const [lineIndex, fragment] of lines.entries()) {
      const firstPhysicalLine = holdsPictureMarker(fragment, lineIndex);
      // The mark's box already holds the bullet.
      const originalLine = firstPhysicalLine && lineIndex !== 0 && fragment.markAdvance === undefined
        ? {
            ...fragment,
            ascent: Math.max(fragment.ascent, pictureMarkerHeightPt!),
            visibleAscent: Math.max(fragment.visibleAscent ?? fragment.ascent, pictureMarkerHeightPt!),
            ...(markerFragment!.inlinePictureTextSingle === undefined ? {} : {
              inlinePictureTextSingle: Math.max(
                fragment.inlinePictureTextSingle ?? 0,
                markerFragment!.inlinePictureTextSingle,
              ),
            }),
          }
        : fragment;
      // Windows Word 16.0 #1883 controls keep the same marker union beside a
      // square-wrapped float (a 42pt Symbol bullet raises the first line).
      // WORD_NUMBERING_MARKER_FIRST_LINE_UNION: the first line keeps body
      // descent in the measured modes. Marker eligibility beside floats and
      // under atLeast is still bounded to the earlier mode-15 controls.
      // Correct body allocation here; note reserves must retain their measured
      // separator/line boxes even when excess body height changes pagination.
      const windowsMarkerUnion = compat.textMarkerFirstLineUnionMode15;
      const markerAscentOnly = compat.textMarkerKeepsBodyDescent;
      const onFirstPhysicalLine = lineIndex === 0 || (windowsMarkerUnion
        && lines[0]?.physicalLineIndex !== undefined
        && fragment.physicalLineIndex === lines[0]!.physicalLineIndex);
      const markerBox = onFirstPhysicalLine && !continuation
        && (windowsMarkerUnion || !placement.wrap)
        // On a grid single lines and automatic multiples of horizontal text
        // and of vertical sections were measured, other turned text was not.
        && (!context.lineGrid.active || (markerAscentOnly && context.lineSpacing?.rule !== 'atLeast'
          && (uprightVerticalLine || (!verticalLine && environment.verticalPageFrame !== true))
          && !environment.nonHorizontalContainerFlow))
        && (context.lineSpacing == null
          || (windowsMarkerUnion && context.lineSpacing.rule === 'atLeast')
          || (context.lineSpacing.rule === 'auto' && context.lineSpacing.value >= 1))
        && !context.hasRuby
        && !originalLine.inlinePictureTextSingle
        ? environment.firstLineNumberingMarkerBox : undefined;
      const markerAscent = markerBox && markerBox.ascentPt + markerPositionPt;
      const markerDescent = markerBox && markerBox.descentPt - markerPositionPt;
      // WORD_VERTICAL_LINE_CENTRED_BOX: in a vertical section the label's box
      // is centred on the line's axis as a run's is, so it raises the line by
      // what its half has over the head side of the text's single line.
      const verticalHeadLeadingPt = Math.max(0,
        originalLine.intendedSingle - originalLine.ascent - originalLine.descent) / 2;
      const verticalMarkerAscent = uprightVerticalLine && markerBox
        ? (markerBox.verticalAscentPt ?? 0) + markerPositionPt : undefined;
      const line = verticalMarkerAscent !== undefined
        ? (verticalMarkerAscent > originalLine.ascent + verticalHeadLeadingPt
          ? raisedLine(originalLine, verticalMarkerAscent, originalLine.descent + verticalHeadLeadingPt)
          : originalLine)
        : markerAscentOnly
        ? (markerAscent !== undefined && Number.isFinite(markerAscent)
          && markerAscent > originalLine.ascent
          ? raisedLine(originalLine, markerAscent, originalLine.descent)
          : originalLine)
        : markerAscent !== undefined && markerDescent !== undefined
          && Number.isFinite(markerAscent) && Number.isFinite(markerDescent)
          ? {
              ...originalLine,
              ascent: Math.max(originalLine.ascent, markerAscent),
              descent: Math.max(originalLine.descent, markerDescent),
              visibleAscent: Math.max(originalLine.visibleAscent ?? originalLine.ascent, markerAscent),
              visibleDescent: Math.max(originalLine.visibleDescent ?? originalLine.descent, markerDescent),
              intendedSingle: Math.max(originalLine.intendedSingle, markerBox?.intendedSinglePt ?? 0),
              visibleIntendedSingle: Math.max(originalLine.visibleIntendedSingle ?? originalLine.intendedSingle,
                markerBox?.intendedSinglePt ?? 0),
            }
          : originalLine;
      const textSinglePt = Math.max(
        originalLine.ascent + originalLine.descent,
        originalLine.intendedSingle,
      );
      const markerNaturalPt = markerAscentOnly ? line.ascent + line.descent
        : Math.max(line.ascent + line.descent, markerBox?.intendedSinglePt ?? 0);
      const markerRaisesBox = line !== originalLine
        && markerNaturalPt > textSinglePt;
      const specified = specifiedParagraph
        ? specifiedTextLineMetrics(line, context, paragraph, compat,
            environment.verticalPageFrame === true, environment.paragraphMarkShapeInput,
            markerRaisesBox ? markerNaturalPt : undefined, environment.nonHorizontalContainerFlow)
        : null;
      // WORD_PICTURE_BULLET_LINE_PARTICIPATION: a picture bullet that supplies
      // an East Asian line's ascent counts grid cells together with the
      // text's descent.
      const pictureMarkerGridCountPt = firstPhysicalLine
        && pictureMarkerHeightPt! >= line.ascent
        ? Math.max(line.gridCountSingle, line.ascent + line.descent)
        : undefined;
      // Automatic multiples add the text's own leading to the raised box; an
      // atLeast line takes the larger of its minimum and that box (below).
      let advancePt = fragment.markAdvance !== undefined && line === fragment ? fragment.markAdvance
        : specified ? specified.advancePt
        : markerRaisesBox && !context.lineGrid.active && context.lineSpacing?.rule !== 'atLeast'
        ? markerNaturalPt + (originalLine.positionAuto?.normalSinglePx ?? textSinglePt)
          * ((context.lineSpacing?.value ?? 1) - 1)
        : context.hasRuby
        ? uniformRubyAdvancePt
        : lineBoxHeight(
            context.lineSpacing,
            line.ascent,
            line.descent,
            1,
            grid,
            false,
            line.intendedSingle,
            // §17.6.5 cell rounding is gated by the line's script; a Latin-only
            // line in a CJK paragraph keeps its natural height.
            line.eastAsian ?? false,
            pictureMarkerGridCountPt ?? line.gridCountSingle,
            undefined,
            line.positionAuto,
            line.inlinePictureTextSingle,
            line.latinGridCountSingle,
          );
      // §20.4.2.8: wp:inline objects affect their line's height like glyphs.
      // §17.6.5 / §17.3.1.32 govern grid participation and the exact override.
      // WORD_INLINE_OBJECT_GRID_LINE_ALLOCATION reuses text grid allocation
      // and the existing centered baseline for pictures/charts/shapes;
      // retain the separate atLeast path and floating-anchor origin rules.
      void WORD_INLINE_OBJECT_GRID_LINE_ALLOCATION;
      if (context.lineGrid.active
        && (context.lineSpacing == null || context.lineSpacing.rule === 'auto')
        // Only an object supplying the line's ascent owns this allocation.
        // A small object beside taller text must retain that text's grid policy.
        && line.ascent + line.descent >= line.intendedSingle
        && (line.segments.some((segment) => 'imagePath' in segment && !segment.anchor
          && segment.heightPt >= line.ascent)
          // A picture-bullet marker on the first line is that inline object
          // (WORD_PICTURE_BULLET_LINE_PARTICIPATION).
          || (firstPhysicalLine && pictureMarkerHeightPt! >= line.ascent))) {
        advancePt = snapParagraphLineToGrid(advancePt, grid);
      }
      allocations.push({ layout: line, advancePt });
    }
    return { allocations, uniformRubyAdvancePt };
  };

  const wrapContext: WrapLayoutCtx | undefined = placement.wrap
    ? {
        startPageY: cursorPt,
         keepsHead: segments.some((segment) => 'isTab' in segment),
         resolveLines: resolveMarkLine,
        resolveLineAdvances: (lines) => allocateLines(lines).allocations.map(line => line.advancePt),
        paraX: paragraphXPt,
        // Raw COLUMN band (placement) for the topAndBottom gate; paraX above is
        // the indented text band for the square side-gap math (§20.4.2.20 vs
        // §20.4.2.17). See WrapLayoutCtx.columnXPt.
        columnXPt: placement.paragraphXPt,
        columnWidthPt: placement.availableWidthPt,
        floats: [],
        paragraphMarkLineStartWidth: markStartWidthPt,
        hasExclusions: placement.wrap!.hasExclusions,
        ...(environment.numberingFirstLine && !continuation
          ? { numberingFirstLine: environment.numberingFirstLine } : {}),
        lineWindow: (input) => placement.wrap!.lineWindow(input),
        ...(placement.wrap.clearBreak
          ? { clearBreak: (query: ClearBreakQuery) => placement.wrap!.clearBreak!(query) } : {}),
        // WORD_GRID_LINE_CONTENT_FIT_ADMISSION (mode 15): a snapped automatic
        // single line meets floats with its centred content box; the trailing
        // grid leading below it does not reach a float.
        ...(compat.gridLineWrapBandExcludesTrailingLeading && isGridLineRule(grid)
          && (context.lineSpacing == null
            || (context.lineSpacing.rule === 'auto' && context.lineSpacing.value === 1))
          ? { probeTrailingLeading: (line: LayoutLine, advancePx: number) =>
            Math.max(0, (advancePx - Math.max(line.ascent + line.descent, line.intendedSingle ?? 0)) / 2) }
          : {}),
        lineBoxH: (ascent, descent, _hasRuby, intendedSingle, eastAsian, gridCountSingle, positionAuto, inlinePictureTextSingle, latinGridCountSingle) => lineBoxHeight(
          context.lineSpacing,
          ascent,
          descent,
          1,
          grid,
          context.hasRuby,
          intendedSingle ?? 0,
          // §17.6.5 cell rounding follows this line's script, matching text boxes;
          // ruby paragraphs retain their established uniform paragraph resolver.
          context.hasRuby ? context.hasEastAsianText : (eastAsian ?? false),
          gridCountSingle,
          undefined,
          positionAuto,
          inlinePictureTextSingle,
          latinGridCountSingle,
        ),
        pageH: placement.clearStopYPt ?? Number.POSITIVE_INFINITY,
      }
    : undefined;
  const lineFit = wordJustifiedLineFit(
    paragraph.alignment, compat, context.baseRtl, context.wordWrap !== false,
    context.baseRtl ? context.physicalIndentLeftPt : context.physicalIndentRightPt + rightGridAdjustmentPt,
  );
  // WORD_UNMARKED_ARABIC_KASHIDA_SOURCE_SPACE: admission only. Retain the
  // same reserve and acquired separator advance; final justification/paint
  // still consumes its existing visible-prefix policy independently. Flattened
  // compatibility shapes have no authoritative WML run-direction provenance;
  // an absent flag there cannot establish the observed unmarked-run class.
  const chargeArabicSourceSpace = !context.runDirectionUnauthored && wordUnmarkedArabicKashidaChargesSourceSpace(
    paragraph, compat, context.baseRtl, context.wordWrap !== false,
    environment.verticalCJK !== true
      && (environment.pageWritingMode === undefined || environment.pageWritingMode === 'horizontal-tb'),
  );
  // WORD_KINSOKU_TABLES library policy: a paragraph (or continuation
  // fragment) whose lines under the per-language tables overflow their band
  // or cut a Latin word is laid out whole with the document's established
  // rules instead, segments included (their seams depend on the rules). The
  // pass stops at the first such line.
  const fallsBack = context.established !== undefined;
  const withoutFirstIndent = !continuation && context.firstIndentPt !== 0 && !paragraph.numbering
    && equationIgnoresFirstIndent(segments, paragraphWidthPt);
  let lines: LayoutLine[];
  try {
    lines = layoutLines(
      measurer.context,
      segments,
      paragraphWidthPt,
      // ECMA-376 §17.3.1.12: first-line and hanging indents apply only to the
      // paragraph's first line, not to a continuation measured in another column.
      continuation || withoutFirstIndent ? 0 : context.firstIndentPt,
      1,
      [...context.tabStops],
      wrapContext,
      fontFamilyClasses,
      context.physicalIndentLeftPt,
      context.kinsoku,
      grid,
      context.defaultTabPt,
      paragraphWidthPt + context.physicalIndentRightPt + rightGridAdjustmentPt,
      context.baseRtl,
      context.isJustified,
      context.stretchLastLine,
      continuation?.boundary,
      placement.noWrap ? 'unwrapped' : undefined,
      environment.verticalGlyphMeasurement,
      context.overflowPunct ?? true,
      (wordJustifiedInterwordCompressionApplies(
        paragraph.alignment, compat,
      ) || producerJustifiedCompression(paragraph)) && environment.verticalCJK !== true
        // The added alignment capability is bounded to the existing LTR gap
        // representation. Strong RTL text and authored HL1 marks need physical
        // source-gap ownership; the scalar fit allowance does not own those
        // physical edges. This is a model boundary, not a font rule or a complete
        // character-level UAX#9 proof.
        && ((paragraph.alignment !== 'distribute' && paragraph.alignment !== 'lowKashida')
          || (!context.baseRtl && !segmentsHaveRtl(segments)))
        ? {
            admissionOnly: paragraph.alignment === 'distribute' || paragraph.alignment === 'lowKashida',
            shares: wordJustifiedSharesApply(paragraph.alignment, compat)
              ? justifiedGapCharacters(paragraph.alignment, compat.justifiesWordSpacesOnly)
              : undefined,
            marksHang: compat.eastAsianDefaultFont,
          }
        : false,
      chargeArabicSourceSpace && lineFit ? { ...lineFit, rtlVisiblePrefix: false } : lineFit,
      context.cjkClosingMarkHang,
      {
        alignment: paragraph.alignment,
        runDirectionUnauthored: context.runDirectionUnauthored,
        lineEndJustificationBeforeMode15: compat.lineEndJustificationBeforeMode15,
      },
      context.lineEdgeRules,
      layoutLimitScaleOf(environment.layoutServices),
      fallsBack,
      context.wordWrap !== false,
    );
  } catch (error) {
    if (!(error instanceof KinsokuTablesUnsafeStop)) throw error;
    return measureParagraph(paragraph, establishedParagraphContext(context), placement, measurer, environment,
      continuation);
  }
  if (fallsBack && lines.some(line => line.kinsokuTablesUnsafe === true)) {
    return measureParagraph(paragraph, establishedParagraphContext(context), placement, measurer, environment,
      continuation);
  }
  if (!wrapContext) lines = resolveMarkLine(lines);
  if (withoutFirstIndent && lines.length > 0) lines[0]!.withoutFirstIndent = true;
  if (lines.length === 0) return measureMarkOnly(!segments.some(segment => 'imagePath' in segment && segment.anchor));
  // WORD_VERTICAL_LINE_CENTRED_BOX: the empty line a terminal manual break
  // opens (§17.3.3.1) holds only the paragraph mark, so a vertical line is
  // measured as an empty paragraph's mark line (WORD_EMPTY_MARK_ASCII_FACE),
  // one vertical single line of the mark.
  // Library scope: a float-wrapped paragraph keeps the line its wrap search
  // allocated (the allocation is fixed by then).
  const verticalMarkLine = environment.verticalCJK === true || environment.verticalFrameLines !== undefined;
  const finalLine = lines.at(-1)!;
  const trailingMark = verticalMarkLine && !placement.wrap && lines.length > 1
    && finalLine.segments.length === 0 && finalLine.endsWithBreak !== true
    ? paragraphMarkLineMetrics(
        paragraph, 1, grid, context.hasRuby, markUsesEastAsianGrid, measurer.context, fontFamilyClasses,
        context.lineSpacing, environment.resolvedLocalFonts, environment.layoutServices?.text,
        environment.paragraphMarkShapeInput, compat.useFeLayout, 0, true, true,
      )
    : undefined;
  if (trailingMark) {
    finalLine.ascent = trailingMark.ascentPx;
    finalLine.descent = trailingMark.descentPx;
    finalLine.intendedSingle = trailingMark.intendedSinglePx;
  }

  const { allocations, uniformRubyAdvancePt } = allocateLines(lines);
  // The mark line holds no ruby: it keeps its own extent in a ruby paragraph
  // too (word-ruby-paragraph-uniform-line-advance spans the text lines).
  if (trailingMark) {
    allocations[allocations.length - 1] = { layout: finalLine, advancePt: trailingMark.advancePx };
  }
  const firstLineTopPt = allocations[0]!.layout.wrapAllocation?.topYPt;
  if (spaceBeforeFollowsFloat && firstLineTopPt !== undefined
    && firstLineTopPt > naturalFirstLineTopPt + FLOAT_OVERLAP_EPS) {
    return restartedAt(firstLineTopPt);
  }
  const measuredLines: MeasuredLine[] = [];
  let physicalLineIndex: number | undefined;
  let physicalTopPt = cursorPt;
  for (const { layout: line, advancePt } of allocations) {
    // A wrap top is valid only after the fixed point used this allocation for
    // this physical line. Fragment tops share that allocation; equal numeric
    // tops alone do not establish physical-line identity.
    const allocation = line.wrapAllocation;
    if (placement.wrap && (!allocation
      || allocation.physicalLineIndex !== line.physicalLineIndex
      || allocation.topYPt !== line.topY
      || allocation.advancePt !== advancePt)) {
      throw new LayoutInvariantError('INVALID_GEOMETRY', 'line origin does not own its allocated advance');
    }
    const samePhysicalLine = line.physicalLineIndex !== undefined
      && line.physicalLineIndex === physicalLineIndex;
    const topYPt = allocation?.topYPt ?? (samePhysicalLine ? physicalTopPt : cursorPt);
    physicalLineIndex = line.physicalLineIndex;
    physicalTopPt = topYPt;
    if (joinsNext) {
      // WORD_HIDDEN_ANCHOR_PARAGRAPH_JOINS_NEXT: its only line holds anchor
      // hosts; it keeps its place (the drawings' paragraph top) and no extent.
      measuredLines.push({ layout: { ...line, ascent: 0, descent: 0, intendedSingle: 0 }, topYPt, advancePt: 0 });
      cursorPt = topYPt;
      continue;
    }
    measuredLines.push({ layout: line, topYPt, advancePt });
    cursorPt = topYPt + advancePt;
  }

  const lastLine = measuredLines[measuredLines.length - 1];
  // Only bounded recovery windows request this projection. Segment indices
  // belong to the shaped window; source-run positions survive a destination's
  // changed PAGE width and a different window size. Use the segment builder's
  // ownership, including coalesced sequences and consumed trailing spaces.
  let lineEndSourceRuns: MeasuredParagraph['lineEndSourceRuns'];
  if (environment.retainSourceRunBoundaries) {
    const offsets = new Map<number, number>();
    const starts = segments.map(segment => {
      const runIndex = segment.sourceRunIndex;
      if (runIndex === undefined || !('text' in segment)) throw new Error('Unsupported note source window segment');
      const offset = offsets.get(runIndex) ?? 0;
      offsets.set(runIndex, offset + segment.text.length);
      return offset;
    });
    lineEndSourceRuns = measuredLines.map(({ layout }) => {
      const boundary = layout.consumedEnd;
      if (!boundary) throw new Error('Note source window omitted its consumed boundary');
      const segment = segments[boundary.segIndex];
      if (!segment) return { runIndex: paragraph.runs.length, offset: 0 };
      const sequence = segment.sourceTextSequence;
      if (sequence) {
        const offset = (segment.sourceTextOffset ?? 0) + boundary.charOffset;
        let low = 0, high = sequence.length;
        while (low < high) {
          const middle = Math.floor((low + high) / 2);
          if (sequence[middle]!.end <= offset) low = middle + 1;
          else high = middle;
        }
        const owner = sequence[low];
        return owner ? { runIndex: owner.runIndex, offset: offset - owner.start }
          : { runIndex: sequence.at(-1)!.runIndex + 1, offset: 0 };
      }
      const runIndex = segment.sourceRunIndex!;
      const offset = starts[boundary.segIndex]! + boundary.charOffset;
      return offset >= offsets.get(runIndex)! ? { runIndex: runIndex + 1, offset: 0 } : { runIndex, offset };
    });
  }
  return {
    ...(lineEndSourceRuns ? { lineEndSourceRuns } : {}),
    lines: measuredLines,
    markOnly: false,
    requestedSpaceBeforePt,
    requestedSpaceAfterPt,
    uniformRubyAdvancePt,
    contentStartYPt: measuredLines[0].topYPt,
    contentEndYPt: cursorPt,
    lastLineBelowBaselinePt: lineBelowBaselinePx(
      lastLine.advancePt,
      lastLine.layout.ascent,
      lastLine.layout.descent,
    ),
    placement: recordedPlacement,
  };
}

/** WORD_EQUATION_NO_FIRST_LINE_INDENT: whether nothing but display equations
 * stands before the first line break, each with a drawing that fits between the
 * left and right indents. */
function equationIgnoresFirstIndent(segments: readonly LayoutSeg[], widthPt: number): boolean {
  let equations = false;
  for (const segment of segments) {
    if ('lineBreak' in segment) break;
    if (!('math' in segment) || !segment.display) return false;
    let drawing = segment.mathMetadata;
    while (drawing?.broken) drawing = drawing.broken;
    if (drawing && drawing.available !== false && !fitsLineWidth(drawing.widthEm * segment.fontSize, widthPt)) return false;
    equations = true;
  }
  return equations;
}

function horizontalRuleOf(
  paragraph: ParagraphLayoutSource,
  segment: LayoutSeg,
): ParagraphShapeRun['horizontalRule'] {
  if (!('imagePath' in segment) || segment.inlineShape !== true || segment.sourceRunIndex === undefined) return undefined;
  return (paragraph.runs[segment.sourceRunIndex] as Partial<ParagraphShapeRun> | undefined)?.horizontalRule;
}

/** Sizes every VML horizontal rule (Part 4 §19.1.2 `o:hr`) in `segments` and
 * gives it a line of its own (WORD_VML_HORIZONTAL_RULE_LINE), in one forward
 * pass that rebuilds the array in place. `referenceWidthPt` is the base of
 * `o:hrpct` (WORD_VML_HORIZONTAL_RULE_PERCENT, less the paragraph indents);
 * where no page frame is known the paragraph's own width stands in. */
export function expandHorizontalRuleLines(
  segments: LayoutSeg[],
  paragraph: ParagraphLayoutSource,
  input: Readonly<{
    continuation: boolean; paragraphWidthPt: number; firstIndentPt: number; referenceWidthPt: number;
    /** The single line of a rule's run font. */
    runLinePx?: (font: NumberingMarkerShapeInput) => number;
  }>,
): void {
  const expanded: LayoutSeg[] = [];
  for (const [segmentIndex, segment] of segments.entries()) {
    const rule = horizontalRuleOf(paragraph, segment);
    if (!rule) {
      const previous = expanded.at(-1);
      if (previous && !('lineBreak' in segment) && !('lineBreak' in previous)
        && horizontalRuleOf(paragraph, previous) !== undefined) expanded.push(ruleBreak(previous, segment));
      expanded.push(segment);
      continue;
    }
    const image = segment as LayoutImageSeg;
    // A rule that opens the paragraph is on its first line, which the
    // first-line or hanging indent (§17.3.1.12) narrows or widens; any other
    // rule is on a continuation line.
    const lineWidthPt = segmentIndex === 0 && !input.continuation
      ? Math.max(1, input.paragraphWidthPt - input.firstIndentPt) : input.paragraphWidthPt;
    const box = horizontalRuleBox(
      rule, image.widthPt, image.heightPt, input.referenceWidthPt, input.paragraphWidthPt, lineWidthPt,
    );
    image.widthPt = box.widthPt;
    image.objectSizePt = box.objectSizePt;
    image.heightPt += 2 * WORD_VML_HORIZONTAL_RULE_GAP_PT;
    image.effectExtent = [0, WORD_VML_HORIZONTAL_RULE_GAP_PT, 0, WORD_VML_HORIZONTAL_RULE_GAP_PT];
    const font = segments.length === 1
      ? (paragraph.runs[image.sourceRunIndex!] as Partial<ParagraphShapeRun>).inlineObjectShapeInput : undefined;
    if (font && input.runLinePx) image.objectRunBaselineMinimumPx = input.runLinePx(font);
    // A position:relative offset still moves the painted rule (§19.1.2.19).
    const offsetPt = (image.inlineOffsetXPt ?? 0) + box.alignOffsetPt;
    if (offsetPt) image.inlineOffsetXPt = offsetPt;
    const previous = expanded.at(-1);
    if (previous && !('lineBreak' in previous)) expanded.push(ruleBreak(previous, segment));
    expanded.push(segment);
  }
  segments.length = 0;
  for (const segment of expanded) segments.push(segment);
}

/** Line box of a VML horizontal rule (Part 4 §19.1.2 `o:hr`). Length:
 * `o:hrpct` of `referenceWidthPt` (WORD_VML_HORIZONTAL_RULE_PERCENT and
 * WORD_VML_HORIZONTAL_RULE_LINE); with `o:hrpct="0"` the shape's own `width`.
 * `o:hralign` (ST_HrAlign §19.2.3.16, default left) places it in a box
 * `alignWidthPt` wide from the line start (WORD_VML_HORIZONTAL_RULE_LINE). The
 * segment is exactly the line it sits on, `lineWidthPt`, so paragraph
 * alignment finds no free space; the rule may paint past it, like any
 * oversized inline object. */
export function horizontalRuleBox(
  rule: NonNullable<ParagraphShapeRun['horizontalRule']>,
  authoredWidthPt: number,
  heightPt: number,
  referenceWidthPt: number,
  alignWidthPt: number,
  lineWidthPt: number,
): { widthPt: number; objectSizePt: readonly [number, number]; alignOffsetPt: number } {
  const ruleWidthPt = Math.max(0, rule.widthFraction === null ? authoredWidthPt : referenceWidthPt * rule.widthFraction);
  const freePt = Math.max(0, alignWidthPt - ruleWidthPt);
  return {
    widthPt: lineWidthPt,
    objectSizePt: [ruleWidthPt, heightPt],
    alignOffsetPt: rule.align === 'center' ? freePt / 2 : rule.align === 'right' ? freePt : 0,
  };
}

/** The forced break between a rule and the content beside it
 * (WORD_VML_HORIZONTAL_RULE_LINE). It never ends an empty line; its size is
 * the text's for the empty-line fallback only. */
function ruleBreak(before: LayoutSeg, after: LayoutSeg): LayoutLineBreak {
  const fontSize = 'fontSize' in before ? before.fontSize : 'fontSize' in after ? after.fontSize : 0;
  return { lineBreak: true, fontSize, measuredWidth: 0 };
}

/** A model source's paragraph that compresses justified spaces as Word's
 * mode 15 does (`__justifiedCompression`, set by a model source for
 * LibreOffice's JustifyLinesWithShrinking); DOCX never sets it. */
function producerJustifiedCompression(paragraph: Readonly<{ alignment?: string | null }>): boolean {
  const alignment = paragraph.alignment;
  return (paragraph as { readonly __justifiedCompression?: boolean }).__justifiedCompression === true
    && (alignment === 'both' || alignment === 'justify' || alignment === 'distribute');
}
