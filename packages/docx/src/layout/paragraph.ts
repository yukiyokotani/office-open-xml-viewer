import { layoutLimitScaleOf } from './runtime-state.js';
import { paintKey } from '../line-breaker/text-sequence.js';
import { visualClusters } from './visual-cluster-geometry.js';
import { hasNativeUnitReceipt, hasNativeVisiblePrefix } from '../line-breaker/native-unit-contract.js';
import { prepareSourceSpaceCells, type SourceSpaceCells } from './source-space-cells.js';
import { hasRtlDecimalTabCapability } from '../line-breaker/tabs.js';
import { rubyBaseOffsetPx, rubyCellOf, rubyGuideOriginsPx, rubyPieceWideningPx, rubyUsesVerticalLine } from '../line-breaker/ruby-cell.js';
import { verticalGlyphFlow } from '../line-breaker/segment-builder.js';
import { symbolTextCenterPt, symbolTextTurns } from '../line-breaker/vertical-text.js';
import { LIBREOFFICE_FONT_LINE_BOX, WORD_AT_LEAST_LINE_LEADING_BEFORE, WORD_RUBY_LINE_ASCENT, wordAlignedLineOffsetPt, wordExactLineBaselineOffsetPt, wordInlineObjectExactLineApplies, wordInlineObjectExactLineClips, wordInlineObjectExactLineHangsFromTop, wordInlineObjectExactLineReflectsClipped, wordLineEndJustification } from './line-compatibility.js';
import { compatOf, DEFAULT_DOCX_COMPAT_PROFILE, type DocxCompatProfile } from './compat-profile.js';
import {
  countedSpacingAdvance,
  countSpacingCharacters,
  bidiLevelChanges,
  hasCursiveJoining,
  resolvedBidiLevels,
  textSpacingAdvance,
} from '../character-spacing.js';
import { ownValue } from '@silurus/ooxml-core/internal/own-key';
import {
  charSpacingDeltaPx,
  condensedCharacterAdjustments,
  condensedClusterFloorPx,
  condensedSpacingMayFloor,
  condensedUnitAdvancesPx,
  condensedUnitsFloor,
  contextualGraphemeAdvances,
  segmentCharacterGridDeltaPx,
  type CondensedAdvanceUnits,
} from '../line-breaker/advance.js';
import { shadowInkBounds } from './vml-shadow.js';
import { createParagraphAnchorReferenceWorkBudget } from './resource-budgets.js';
import { addExactRational, exactRationalFromNumber, exactRationalToNumberUp } from './exact-geometry.js';
import { revisionIsOmitted } from './revision-visibility.js';
import { trackedCursivePieces } from './cursive-tracking.js';
import { WORD_NUMBERING_MARKER_POSITION, wordArabicTextKerned, wordEarlierJustifiedSpaceMaximumPt, wordEastAsianAutoSpaceJustifiedMaximumPt, wordKerningApplies, wordLineEndSpaceHangs, wordMode15JustifiedSpaceMaximumPt, wordRtlLineEndSpaceHangs, wordSoftLineJustifiesAtSpacesOnly } from './line-compatibility.js';
import type { LineGapModel } from '../line-breaker/line-gaps.js';
import { distributeLineSlack as distributeProportionalSlack, enumerateGaps, getPresetTextRect, graphemeClusterOffsets, isSeaGraphemeExtend } from '@silurus/ooxml-core';
import { specifiedTextLineMetrics, specifiedTextParagraphIsHomogeneous } from './specified-line-spacing.js';
import { WORD_SQUARE_WRAP_LEAST_GAP_PT, wordTextBoxVerticalMode } from './compatibility.js';
import { wordCellContentClipEscapesInlinePicture, wordExactRowDrawingKeepsBlockIntervalOnly } from './table-compatibility.js';
import {
  autoContrastColor,
  canvasFontString,
  createCanvasFontRoute,
  hasStrongRtl,
} from '@silurus/ooxml-core';
import { quoteCssFontFamily } from '@silurus/ooxml-core/internal/css-font-family';
import {
  effectiveParagraphTabStops,
  mapKinsokuRuleFields,
  paragraphGridRightAdjustmentPt,
  type ParagraphLayoutContext,
} from '../layout-context.js';
import {
  measureParagraph,
  paragraphCharacterGrid,
  type MeasuredParagraph,
  type ParagraphMeasurementEnvironment,
  type ParagraphPlacement as MeasurementPlacement,
  type TextMeasurer,
} from '../paragraph-measure.js';
import { createFloatWrapOracle, type WrapOracle } from './float-wrap-oracle.js';
import { firstFreeGapLeftPt, polygonMeetsRect, type FloatRect } from './float-wrap.js';
import type { AnchorAcquisitionInput } from './anchor-input.js';
import { retainedAnchorChildFrame } from './retained-anchor-child-frame.js';
import { planRetainedAnchorShape } from './retained-anchor-shape.js';
import type {
  LayoutImageSeg,
  LayoutLine,
  LayoutMathSeg,
  LayoutTabSeg,
  LayoutTextSeg,
  DocGridCtx,
} from '../line-layout.js';
import {
  keepsWordLineBoxes,
  effectiveCharacterSpacingPt,
  lineBoxHeight,
  getDefaultFontSize,
  segLetterSpacingPx,
  widthBalanceSpaceAdjustmentForTextPt,
} from '../line-layout.js';
import {
  calcEffectiveFontPx, EAST_ASIAN_RE, independentTextShapeRequest, LIST_LABEL_PICTURE_INSET_PT,
  replaceTextShapeRequest, sequenceProbeShapeRequest, sliceTextShapeRequest, sliceSemanticSlotSpans, shapeRunToDocRun,
} from './text.js';
import { eastAsianUprightPaintOps, plannedCellOwners, uprightFrameRuby, uprightFrameSidewaysOffsetPt } from './vertical-glyph-orientation.js';
import { numberTrackChangeMarkup, runRules, trackChangeMarkup, type TrackChangeMarkup } from './track-changes.js';
import { WORD_FLIPPED_SHAPE_TEXT, WORD_PARAGRAPH_BOX_SIDE_REACH_PT, wordAutoTextColor, wordAutoTextOnShading, wordRunTextEffects, wordTextBoxContentClipBounds, wordUnwrappedTextBoxMaximumBandPt, libraryUnwrappedVerticalTextBoxMaximumBandPt } from './paint-compatibility.js';
import type { BreakRunLayoutFacts, DocRun, ShapeRun } from '../types.js';
import {
  computeLineVisualOrder,
  computeLineSourceCellOrder,
  lineOrderEngineIdentity,
  paragraphLineOrderModel,
  jcIsFullyJustified,
  jcStretchesLastLine,
  resolveAlignEdge,
  segmentsHaveRtl,
} from '../bidi-line.js';
import {
  distributeLineSlack,
  distributedDelta,
  justifiedGapCharacters,
  type DistributeResult,
  type SegStretch,
} from '../text-distribute.js';
import { computeKashidaDistribution, type KashidaLevel } from '../kashida-justify.js';
import { imageResourceKey, vmlPictureResourceKey, vmlStrokeResourceKey, vmlEdgeResourceKey } from './source-key.js';
import { stableFingerprint } from './fingerprint.js';
import { chartResourceKey as canonicalChartResourceKey } from './source-key.js';
import {
  planShapeDrawing,
  type ShapeDrawingPlanResult,
} from './shape-drawing-plan.js';
import {
  normalizeTextBoxInput,
  type NormalizedTextBoxParagraphInput,
  type TextBoxAcquisitionInput,
} from './textbox-input.js';
import {
  numberingMarkerPhysicalLeft,
  numberingMarkerKerning,
  resolveNumberingMarkerGeometry,
  shapeNumberingMarkerText,
} from './numbering-marker.js';
import {
  deepFreezePlainData,
  deepFreezePlainDataWithFrozenAliases,
  isDeepFrozenPlainDataRoot,
  acquisitionYieldsOwnedPlainData,
  hasEngineProvenance,
  sealEngineBuiltPlainData,
  sealEngineDerivedPlainData,
  snapshotPlainData,
} from './plain-data.js';
import { retainedBorderTreatment } from './border-treatment.js';
import type { ParagraphBorderEdges } from './paragraph-border-adjacency.js';
import {
  paragraphBorderHangingOutsetPt,
  paragraphBorderStrokeOutsetPt,
  wordParagraphWaveBorder,
} from './paragraph-border-adjacency.js';
import {
  centeredLeaderGlyphOrigins,
  clampedRuleProbe,
  groupedRunBorderFragments,
  retainedEmphasisGlyphs,
  retainedTextDecorations,
  retainedWavePath,
  retainedWavePhase,
  type RetainedEmphasisClusterInk,
  type RetainedEmphasisMarkInput,
} from './retained-typography.js';
import type { RunTypographyAcquisitionInput } from './typography-input.js';
import { alignedAnchorPlacement, resolveAnchorFrame, resolveAnchorObjectSize, type AnchorFrameRect, type AnchorReferenceFramesInput, type AnchorFrameResult } from './anchor-frame.js';
import { paragraphGapFoldOf, paragraphGapPt } from './paragraph-spacing.js';
import {
  translateDrawing,
  translateLine,
  translateParagraphLayout,
  translatePlacement,
  translatePoint,
  translateRect,
  translateTextBox,
  translateTextBoxStoryTable,
} from './retained-geometry-translation.js';

export { translateParagraphLayout } from './retained-geometry-translation.js';
import { paginationFieldDependency } from './pagination-fields.js';
import {
  ExactConvergenceError,
  convergeExactState,
} from './convergence.js';
import { LayoutInvariantError } from './diagnostics.js';
import {
  commitParagraphWrapRegistry,
  createParagraphWrapRegistry,
} from './paragraph-wrap-registry.js';
import {
  paragraphAcquisitionCacheOf,
  referenceResultsOf,
  type ParagraphAcquisitionRuntimeCache,
} from './runtime-state.js';
import { withReferenceResults } from './reference-fields.js';
import {
  wordLayoutInCellOwnsRowContainment,
  wordRotatedCellPictureFrames,
  wordRotatedCellPictureSpace,
  wordRotatedCellWrappingPicturePlacement,
  wordLayoutInCellReferenceHeightPt,
  wordPreservesLowerLayerSameParagraphComposition,
  wordTextBoxVisibleAnchorExtentPt,
  wordGridPictureLineOriginPt,
  wordFrameAuthoredWidthPt,
  wordWrappingFloatMinTopPt,
  wordWrappingFloatPageRisePt,
  wordWrappingFloatsStayOnPage,
} from './anchor-compatibility.js';
import {
  wordRunVerticalAlignRaisePt,
  wordSnapToCharsEastAsianCellCount,
} from './line-compatibility.js';
import { wordFramePositionExtendsLineBox } from './body-pagination-compatibility.js';
import {
  resolveFloatPlacement,
  type FloatPlacementParticipant,
} from './floats.js';
import { unionLayoutRects } from './rect-union.js';
import type { LayoutTranslation } from './retained-geometry-translation.js';
import {
  measureParagraphIntrinsicWidth,
  type BodyFrameGroup,
} from './frame.js';
import { uprightPhysicalPageFrames } from './context.js';
import {
  createSectionRegionCoordinateSpace,
  transformPoint,
  transformRect,
  transformRectEdges,
  uprightPhysicalExtent,
  logicalBlockStartIsPhysicalRight,
  uprightPageResourceOrientation,
  uprightResourceOrientation,
} from './coordinate-space.js';
import { composeAffine, inverseMapAffinePoint, translationAffine } from './affine.js';
import {
  solveStoryPageFrames,
  storyPageFramesThrough,
  type StoryPageFrames,
} from './story-page-frames.js';
export {
  bodyFrameGroupFor,
  bodyParagraphBorderEdgesFor,
  collectBodyFrameGroups,
  prepareBodyFrameMetadata,
} from './frame.js';
export type { BodyFrameGroup } from './frame.js';
import { reloadParagraphSessionOf } from './reload-paragraph-cache.js';
import type { ParagraphAcquisitionInput, ParagraphImageRun, ParagraphLayoutSource, ParagraphShapeRun } from './text.js';
import type { VerticalGlyphMeasurementService } from './measurement-capabilities.js';
import { uprightDrawingMovePt, type UprightBlockPageIndex } from './upright-block-index.js';
import { drawingMLCollisionEntriesVersion } from './drawingml-collision-registry.js';
import type {
  DrawingLayout,
  DrawingPaintCommand,
  DrawingMLCollisionEntryPt,
  AcquiredParagraphLayoutInput,
  InlineResourceLayout,
  LineLayout,
  LayoutDiagnostic,
  LayoutRect,
  Matrix2DData,
  WritingMode,
  NumberingMarkerShapeInput,
  ParagraphLayout,
  ParagraphPlacement,
  PointPt,
  RetainedGlyphPaintOperation,
  SourceRef,
  StoryLayout,
  FlowContainer,
  TextBoxLayout,
  TextClusterLayout,
  TextDecorationLayout,
  TextPaintOp,
  TextPlacement,
  WrapExclusion,
} from './types.js';

const EMPTY_NOTE_NUMBERS: ReadonlyMap<string, number> = new Map();

function finitePt(value: number, name: string): number {
  if (!Number.isFinite(value)) throw new RangeError(`${name} must be finite`);
  return value;
}

function finiteNonNegative(value: number, name: string): number {
  if (!Number.isFinite(value) || value < 0) {
    throw new RangeError(`${name} must be finite and non-negative`);
  }
  return value;
}

export type MeasuredTextPlanSegment = Readonly<
  Omit<TextPlacement, 'origin' | 'bounds' | 'advancePt' | 'paintOps'> & {
    measuredWidthPt: number;
    /** Acquisition-only grid contribution, independent of run tracking. */
    characterGridDeltaPt?: number;
    basePaintOps: readonly import('./types.js').TextPaintOp[];
    /** Physical advance from the segment origin through the final glyph. Word
     * retains later grid slack for layout but excludes it from a terminal underline. */
    decorationTerminalAdvancePt?: number;
    /** False when this segment continues the preceding shaped grapheme. */
    breakBefore?: boolean;
    /** WordprocessingML bidi classification facts consumed by the shared UAX#9 seam. */
    rtl?: boolean;
    digitsAsAN?: boolean;
    runIsolate?: 'own' | 'ltr';
    bidiSpan?: LayoutTextSeg['bidiSpan'];
    /** A fitText region, a character-grid cell or a horizontal-in-vertical
     * cell is an atom for paragraph justification. */
    fixedPitch?: boolean;
    /** A list label emitted as leading runs (`LayoutSegSource.listLabel`):
     * its spaces take no justification. */
    listLabel?: true;
    /** The kashida plan's tatweel insertions (code point index, count) the
     * line applied to this segment's paint text. */
    kashidaInsertions?: readonly Readonly<{ beforeCp: number; count: number }>[];
    /** Acquisition-only authority used to shape the final contextual kashida string. */
    textLayoutService?: import('./text.js').TextLayoutService;
    textShapeRequest?: import('./text.js').TextShapeRequest;
    /** Private acquisition receipt, consumed before publishing paint. */
    nativeBaseDirection?: 'ltr' | 'rtl';
    nativeVisiblePrefix?: import('./text.js').NativeVisiblePrefixAuthority;
    /** Selected face's font box, retained independently of authored decoration
     * so application overlays can use the same character-height rectangle. */
    selectedFaceFontBox?: Readonly<{ ascentPt: number; descentPt: number }>;
    retainedGeometry?: RetainedTextGeometryPlan;
    /** WORD_JUSTIFIED_STRETCH_ORDER: the advance a U+0020 of this segment
     * reaches before any other gap widens, where it does not follow from the
     * space's own advance. */
    widestSpacePt?: number;
    /** WORD_EAST_ASIAN_AUTO_SPACE gap before this segment's first glyph:
     * the applied advance (already in `measuredWidthPt`) and its natural
     * quarter em. */
    autoSpace?: Readonly<{ appliedPt: number; naturalPt: number }>;
    /** WORD_KERNED_SPACE_PAIRS pair with the preceding piece, already in
     * `measuredWidthPt` and in the cluster offsets. */
    leadingSeamPairPt?: number;
    /** Its cluster-origin operations are split at bidi level changes
     * (balancedPaintSpacing, a varying segment on a line that may reorder),
     * so paint places them in bidi order. Private to the plan. */
    levelUniformSplitPaint?: true;
    /** FORMATTING_SEAM_NO_BREAK: the paints of the runs whose text this
     * segment holds, where they differ (paintSpanPlan). Private to the plan:
     * the placed piece publishes {@link TextPlacement.paintSpans}. */
    paintPlan?: readonly PaintSpanPlan[];
  }
>;

/** One run's paint over its stretch of a segment that holds the text of
 * several runs (source offsets, as the segment's clusters). */
interface PaintSpanPlan {
  readonly range: import('./types.js').TextRange;
  readonly sourceRunIndex: number;
  readonly color: TextPlacement['color'];
  readonly background?: string;
  /** The background is a highlight (§17.3.2.15), not run shading. */
  readonly highlight?: true;
  /** The decoration geometry of the stretch: `base` holds its own ink. */
  readonly geometry?: Pick<RetainedTextGeometryPlan, 'base' | 'underline' | 'strike'>;
  /** `word-snap-to-chars-terminal-underline` for an underlined stretch that
   * another follows: the advance from the segment's origin through the ink
   * of the stretch's final glyph (MeasuredTextPlanSegment's
   * decorationTerminalAdvancePt is that of the segment's end). */
  readonly terminalAdvancePt?: number;
  /** How far before the pen of its first cluster the stretch begins: a
   * horizontal cluster on a §17.6.5 snapToChars grid is drawn centred in
   * its cells, and the stretch is the cells. */
  readonly leadPt?: number;
}

type RetainedInkMetric = Pick<
  import('./text.js').GlyphMeasurement,
  'ascentPt' | 'descentPt' | 'inkBounds'
>;

interface RetainedTextGeometryPlan {
  readonly base: RetainedInkMetric;
  readonly underline?: Readonly<{
    authoredStyle?: string;
    color: string;
    probe: RetainedInkMetric;
    /** Set on raised and lowered text (joinRaisedUnderlines). */
    vertAlign?: 'super' | 'sub';
  }>;
  readonly strike?: Readonly<{
    double: boolean;
    probe: RetainedInkMetric;
  }>;
  readonly emphasis?: Readonly<{
    authored: string;
    glyph: string;
    mark: RetainedEmphasisMarkInput;
    clusterInk: readonly RetainedEmphasisClusterInk[];
  }>;
}

function retainedTypographyInput(
  run: import('./text.js').ParagraphLayoutRun | undefined,
): RunTypographyAcquisitionInput | undefined {
  if (!run || (run.type !== 'text' && run.type !== 'field')) return undefined;
  return (run as typeof run & Readonly<{
    typographyInput?: RunTypographyAcquisitionInput;
  }>).typographyInput;
}

export interface MeasuredTabPlanSegment {
  readonly kind: 'tab';
  readonly range: import('./types.js').TextRange;
  readonly sourceRunIndex?: number;
  readonly measuredWidthPt: number;
  /** WORD_ALIGNED_TAB_CELL_FIT_BACK: gap the tab may still take from the slack. */
  readonly alignedGapLimitPt?: number;
  readonly leader: import('./types.js').TabPlacement['leader'];
  readonly fontSizePt: number;
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: Readonly<{
    readonly base: RetainedInkMetric;
    readonly authoredStyle?: string;
    readonly color: string;
    readonly probe: RetainedInkMetric;
  }>;
  readonly leaderShape?: Readonly<{
    glyph: string;
    advancePt: number;
    fontRoute: import('@silurus/ooxml-core').CanvasFontRoute;
    fontSizePt: number;
    fontWeight: number;
    fontStyle: 'normal' | 'italic';
    color: import('./types.js').TextColorPolicy;
  }>;
  /** w:position of the tab's run: the baseline of its leader and underline. */
  readonly raisePt?: number;
}

export interface MeasuredResourcePlanSegment {
  readonly kind: 'resource';
  readonly range: import('./types.js').TextRange;
  readonly sourceRunIndex?: number;
  readonly measuredWidthPt: number;
  readonly resourceKey: string;
  readonly resourceKind: import('./types.js').InlineResourceKind;
  readonly widthPt: number;
  readonly heightPt: number;
  readonly topOffsetPt: number;
  /** Relative paint offset from the pen position (§20.4.2.6 inline effect
   * extent before the object, or a list label's inset); the advance is unchanged. */
  readonly leftOffsetPt?: number;
  readonly orientation?: import('./types.js').UprightResourceOrientation;
  /** WORD_INLINE_ROTATED_PICTURE_LINE_CLIP: paint clipped to the line box's
   * vertical extent. */
  readonly clipToLine?: true;
  /** WORD_CELL_CONTENT_CLIP: a VML picture is painted outside the cell clip. */
  readonly escapesCellClip?: true;
  /** Clockwise turn (degrees) the resource paints with about its box centre. */
  readonly rotationDeg?: number;
}

export interface MeasuredUnavailableResourcePlanSegment {
  readonly kind: 'unavailable-resource';
  readonly range: import('./types.js').TextRange;
  readonly measuredWidthPt: number;
  readonly resourceKind: 'image' | 'chart';
  readonly widthPt: number;
  readonly heightPt: number;
  readonly topOffsetPt: number;
  /** §20.4.2.6 inline effect extent before the object; the advance is unchanged. */
  readonly leftOffsetPt?: number;
  /** WORD_INLINE_OBJECT_EXACT_LINE: the placeholder is clipped to its line
   * like the picture it stands for. */
  readonly clipToLine?: true;
  /** WORD_CELL_CONTENT_CLIP: as the VML picture it stands for. */
  readonly escapesCellClip?: true;
  readonly drawingId: string;
  /** The run whose placeholder drawing this line owns. */
  readonly sourceRunIndex: number;
}

export interface MeasuredInlineDrawingPlanSegment {
  readonly kind: 'inline-drawing';
  readonly range: import('./types.js').TextRange;
  readonly measuredWidthPt: number;
  readonly widthPt: number;
  readonly heightPt: number;
  readonly topOffsetPt: number;
  /** Relative paint offset from the pen position; the advance is unchanged. */
  readonly leftOffsetPt?: number;
  /** WORD_VML_HORIZONTAL_RULE_LINE: a horizontal rule overflows its table
   * cell, painted outside the cell content clip. */
  readonly escapesCellClip?: true;
  readonly drawingId: string;
  /** The run whose shape drawing this line owns. */
  readonly sourceRunIndex: number;
}

export interface MeasuredAnchorHostPlanSegment {
  readonly noteReference?: TextPlacement['noteReference'];
  readonly kind: 'anchor-host';
  readonly measuredWidthPt: 0;
  readonly range: import('./types.js').TextRange;
  readonly sourceMetrics?: Readonly<{ ascentPt: number; descentPt: number }>;
  readonly anchorOccurrenceId?: string;
}

export type MeasuredLinePlanSegment =
  | MeasuredTextPlanSegment
  | MeasuredTabPlanSegment
  | MeasuredResourcePlanSegment
  | MeasuredUnavailableResourcePlanSegment
  | MeasuredInlineDrawingPlanSegment
  | MeasuredAnchorHostPlanSegment;

export interface MeasuredLinePlanInput {
  readonly justifiedCompressionPt?: number;
  /** Advance of the mark that hangs past the band (LayoutLine.hangingMarkPx). */
  readonly hangingMarkPt?: number;
  readonly gapPlan?: LineGapModel;
  readonly range: import('./types.js').TextRange;
  readonly topPt: number;
  readonly baselinePt: number;
  readonly advancePt: number;
  readonly xOffsetPt: number;
  readonly availableWidthPt: number;
  /** Margin extension a tab cell added to this line's band (§17.3.1.37). */
  readonly marginExtensionPt?: number;
  readonly endsWithBreak: boolean;
  readonly segments: readonly MeasuredLinePlanSegment[];
}

export interface PlanLineInput {
  readonly paragraphXPt: number;
  readonly availableWidthPt: number;
  readonly alignment?: string;
  readonly baseRtl: boolean;
  /** The line of an unwrapped text box (ParagraphPlacement.noWrap), whose band
   * does not hold its lines: WORD_WIDE_LINE_STARTS_AT_EDGE is not for it. */
  readonly unwrapped?: boolean;
  readonly isFirstLine: boolean;
  /** Width an end- or centre-aligned list label starts before the label
   * position on this line (LayoutLine.listLabelShiftPx). */
  readonly listLabelShiftPt?: number;
  /** WORD_TOP_LINE_PUNCTUATION_COMPRESSION (LayoutLine.lineStartCompressionPx). */
  readonly lineStartCompressionPt?: number;
  readonly isLastLine: boolean;
  readonly stretchLastLine: boolean;
  /** Exact lines paint run shading through the authored line box. */
  readonly exactLineSpacing?: boolean;
  /** §17.15.3.8 ulTrailSpace: hanging line-end spaces keep their underline. */
  readonly ulTrailSpace?: boolean;
  /** §17.3.1.45 wordWrap off: line-end spaces do not hang. */
  readonly wordWrap?: false;
  /** §17.15.3.5 doNotExpandShiftReturn: a line ended by a manual line break
   * stays unjustified. */
  readonly doNotExpandShiftReturn?: boolean;
  /** compatibilityMode is not 15 (WORD_LINE_END_JUSTIFICATION). */
  readonly lineEndJustificationBeforeMode15?: boolean;
  /** DocxCompatProfile.justifiesWordSpacesOnly. */
  readonly justifiesWordSpacesOnly?: boolean;
  /** DocxCompatProfile.eastAsianDefaultFont. */
  readonly eastAsianDefaultFont?: boolean;
  /** Compatibility shape-text fallback preserves its prior ordering when
   * authoritative WordprocessingML direction provenance is unavailable. */
  readonly runDirectionUnauthored?: boolean;
  /** A thaiDistribute paragraph below mode 15 with no character grid
   *  (WORD_THAI_DISTRIBUTE_PROPORTIONAL_SPREAD). */
  readonly thaiProportionalSpread?: boolean;
  /** The paragraph piece ends at a page or column break (its last line). */
  readonly endsAtHardBreak?: boolean;
  /** The line's paint frame turns its logical top to the physical right in
   * an upright vertical section: underlines go to that over side
   * (`word-vertical-underline-over-side`). */
  readonly underlineOverSide?: true;
  readonly firstLineIndentPt?: number;
  readonly numbering?: Readonly<{
    /** Resolved logical-start offset of the first-line body after the marker;
     * negative when the body starts inside the hanging region. */
    bodyOffsetPt: number;
  }>;
  /** Decimal stop relative to paragraphXPt for Word's numeric no-tab alignment. */
  readonly decimalAutoTabPt?: number;
  /** Effective m:jc for a one-display-math line. Absolute, never bidi-flipped. */
  readonly displayMathJustification?: string;
  /** WORD_EQUATION_LINE_GROUP: the width of the widest `centerGroup` line. */
  readonly displayMathGroupWidthPt?: number;
  readonly line: MeasuredLinePlanInput;
}

function displayMathEdge(justification: string): 'left' | 'right' | 'center' {
  switch (justification) {
    case 'left': return 'left';
    case 'right': return 'right';
    case 'center':
    case 'centerGroup':
    default: return 'center';
  }
}

/** The first equation of a line that holds nothing but display equations. */
function displayMathOf({ segments }: Pick<LayoutLine, 'segments'>): LayoutMathSeg | undefined {
  return segments.length > 0 && segments.every((segment) => 'math' in segment && segment.display)
    ? segments[0] as LayoutMathSeg : undefined;
}

function segmentWidth(segment: MeasuredLinePlanSegment): number {
  return finiteNonNegative(segment.measuredWidthPt, 'segment.measuredWidthPt');
}

function distributionSegments(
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
function withoutLatinIdeographicSpaces(segments: readonly { text?: string }[]): readonly { text?: string }[] {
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
function thaiProportionalClusterAdvance(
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
function lineEndOpensCjkGaps(
  input: Pick<PlanLineInput, 'alignment' | 'lineEndJustificationBeforeMode15'>,
): boolean {
  if (kashidaLevel(input.alignment) !== null) return false;
  return !(input.alignment === 'thaiDistribute' && input.lineEndJustificationBeforeMode15 === true);
}

/** WORD_LINE_END_JUSTIFICATION character spread: `slackPt` shared equally
 * after every grapheme cluster of the line's content (spaces included) but the
 * visually last one. Content starts after the list label, the last tab and the
 * leading indent whitespace; hanging line-end spaces stay outside it. */
function distributeCharacterSlack(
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

function lastTabSegmentIndex(segments: readonly MeasuredLinePlanSegment[]): number {
  for (let index = segments.length - 1; index >= 0; index -= 1) {
    if (segments[index]!.kind === 'tab') return index;
  }
  return -1;
}

/** Whether a 'word-or-centre' line that received no justification is centred:
 * it has visible text and no gap. A right-to-left line whose gaps the bidi
 * kernel leaves closed keeps its logical-start alignment instead. */
function centresWithoutOpportunity(
  segments: readonly MeasuredLinePlanSegment[],
  distSegments: readonly { text?: string }[],
  bidi: boolean,
  firstContentIndex: number,
): boolean {
  if (!segments.some((segment) => segment.kind === 'text' && /\S/.test(segment.text))) return false;
  return !bidi
    || enumerateGaps(distSegments, { firstContentSi: firstContentIndex, lastDrawnSi: Infinity }).gaps.length === 0;
}

interface RtlInteriorSpace {
  /** Segment whose trailing gap moves the next drawn segment over the space. */
  readonly owner: number;
  readonly widthPt: number;
}

const isLineEndSpaces = (segment: MeasuredLinePlanSegment | undefined): boolean =>
  segment?.kind === 'text' && /^ +$/u.test(segment.text);

/** Whether the spaces that end a soft-wrapped line are part of it rather than
 * hang: spaces of a run against the paragraph's direction that follow a run of
 * the other direction or, before mode 15, the right-to-left text of their own
 * run on a right-to-left line (lineLevelParts). */
function endSpacesStayInLine(segments: readonly MeasuredLinePlanSegment[], baseRtl: boolean, beforeMode15: boolean): boolean {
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
function resolveRtlLineEndSpaces(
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

function kashidaLevel(alignment: string | undefined): KashidaLevel | null {
  if (alignment === 'lowKashida') return 'low';
  if (alignment === 'mediumKashida') return 'medium';
  if (alignment === 'highKashida') return 'high';
  return null;
}

/** Width of the cluster a floored operation draws, for anchoring the glyph's
 * trailing edge on the pen in RTL paint. Allocation uses the bounded
 * contextual advance instead. Floored operations are never cursive. */
function drawnGlyphAdvancePt(
  segment: LayoutTextSeg,
  drawnText: string,
  scaleX: number,
  fallbackPt: number,
): number {
  if (!segment.textLayoutService || !segment.textShapeRequest) return fallbackPt;
  return segment.textLayoutService.shape({
    ...independentTextShapeRequest(segment.textShapeRequest, drawnText),
    fontSizePt: calcEffectiveFontPx(segment, 1),
    measure: true,
    clusterGeometry: false,
  }).advancePt * scaleX;
}

/** The shape request of `text`, `segment`'s text with U+0640 added. Its
 * script is Common, so the scripts of the sequence are those of the source
 * and are read from there, as in sequenceProbeShapeRequest. */
function elongatedShapeRequest(
  request: Parameters<typeof replaceTextShapeRequest>[0], text: string,
): ReturnType<typeof replaceTextShapeRequest> {
  return {
    ...replaceTextShapeRequest(request, text),
    sequenceText: request.sequenceText ?? request.substituteContext?.text ?? request.text,
  };
}

/** Whether `text` shaped in `segment`'s context has a cluster whose advance
 * reaches the WORD_CONDENSED_SPACING_ADVANCE_FLOOR. */
function contextualTextFloors(segment: MeasuredTextPlanSegment, text: string): boolean {
  const pitchPt = segment.basePaintOps[0]?.letterSpacingPt ?? 0;
  const gridPt = segment.characterGridDeltaPt ?? 0;
  if (pitchPt >= 0 && gridPt >= 0) return false;
  if (!segment.textLayoutService || !segment.textShapeRequest) {
    throw new Error('Kashida acquisition requires the retained TextLayoutService authority');
  }
  const scaleX = segment.basePaintOps[0]?.scaleX ?? 1;
  const shaped = segment.textLayoutService.shape({
    ...elongatedShapeRequest(segment.textShapeRequest, text),
    measure: true,
    clusterGeometry: true,
  });
  return (shaped.clusters ?? []).some((cluster) => condensedClusterFloorPx(
    text,
    cluster.range,
    cluster.advancePt * scaleX,
    gridPt,
    pitchPt - gridPt,
  ) > 0);
}

/** Whether elongated `text` may shape in `segment`'s retained state. A
 * route language was admitted for the piece's own text (named families draw
 * all of it; core createNamedFamilyOracle). The elongation adds U+0640, so
 * the generated text must pass the same proof: otherwise a fallback face
 * chosen per language (CSS Fonts 4 §5.1/§5.4) would draw it, and the piece
 * keeps its text instead. Text without a route language needs no proof. */
function elongationKeepsRouteLanguage(segment: MeasuredTextPlanSegment, text: string): boolean {
  const service = segment.textLayoutService;
  const request = segment.textShapeRequest;
  if (!service || !request || !request.canvasLanguagePin?.lang) return true;
  return service.shape({ ...elongatedShapeRequest(request, text), measure: false })
    .spans.every((span) => span.fontRoute.lang === undefined
      || service.namedFamiliesDraw?.({
        text: span.text, fontRoute: span.fontRoute, weight: span.font.weight, style: span.font.style,
      }) === true);
}

function contextualAdvance(segment: MeasuredTextPlanSegment, text: string): number {
  if (!segment.textLayoutService || !segment.textShapeRequest) {
    throw new Error('Kashida acquisition requires the retained TextLayoutService authority');
  }
  const scaleX = segment.basePaintOps[0]?.scaleX ?? 1;
  const pitchPt = segment.basePaintOps[0]?.letterSpacingPt ?? 0;
  const gridPt = segment.characterGridDeltaPt ?? 0;
  // WORD_CONDENSED_SPACING_ADVANCE_FLOOR, as in segAdvanceWidth.
  const floors = pitchPt < 0 || gridPt < 0;
  const shaped = segment.textLayoutService.shape({
    ...elongatedShapeRequest(segment.textShapeRequest, text),
    measure: true,
    ...(floors ? { clusterGeometry: true } : {}),
  });
  const floorPt = floors
    ? (shaped.clusters ?? []).reduce((sum, cluster) => sum + condensedClusterFloorPx(
        text,
        cluster.range,
        cluster.advancePt * scaleX,
        gridPt,
        pitchPt - gridPt,
      ), 0)
    : 0;
  return shaped.advancePt * scaleX + textSpacingAdvance(text, gridPt, pitchPt - gridPt, pitchPt)
    + floorPt;
}

function keepGraphemeSafeCuts(
  distribution: DistributeResult | null,
  segments: readonly MeasuredLinePlanSegment[],
): DistributeResult | null {
  if (!distribution) return null;
  if ([...distribution.perSeg.values()].some(stretch => stretch.gapDeltas !== undefined)) {
    // The fit enumerator retained only atomic space opportunities, including
    // combining-mark seams. Suppressing one here would change its arithmetic.
    for (const [index, stretch] of distribution.perSeg) {
      const segment = segments[index];
      if (segment?.kind !== 'text') continue;
      const starts = new Set(segment.clusters.map(cluster => cluster.range.start - segment.range.start));
      const chars = [...segment.text];
      let utf16 = 0;
      const offsets = chars.map(character => { const start = utf16; utf16 += character.length; return start; });
      if (stretch.splitBefore.some(cut => !starts.has(offsets[cut]))) {
        throw new Error('Proportional space justification requires a retained cluster boundary');
      }
    }
    return distribution;
  }
  const totalDeltaPt = distributedDelta(distribution);
  const retained = new Map<number, SegStretch>();
  let gapCount = 0;
  for (const [segmentIndex, stretch] of distribution.perSeg) {
    const segment = segments[segmentIndex];
    let splitBefore = stretch.splitBefore;
    if (segment?.kind === 'text') {
      const allowed = new Set(segment.clusters.slice(1).map((cluster) =>
        cluster.range.start - segment.range.start));
      const codePoints = [...segment.text];
      const utf16Offsets = [0];
      for (const codePoint of codePoints) {
        utf16Offsets.push((utf16Offsets.at(-1) ?? 0) + codePoint.length);
      }
      splitBefore = splitBefore.filter((cut) => allowed.has(utf16Offsets[cut] ?? -1));
    }
    const next = segments[segmentIndex + 1];
    const trailingGap = stretch.trailingGap
      && !(next?.kind === 'text' && next.breakBefore === false);
    gapCount += splitBefore.length + (trailingGap ? 1 : 0);
    retained.set(segmentIndex, {
      splitBefore: [...splitBefore],
      trailingGap,
      internalStretch: 0,
    });
  }
  if (gapCount === 0) return null;
  const perGap = totalDeltaPt / gapCount;
  for (const stretch of retained.values()) {
    stretch.internalStretch = stretch.splitBefore.length * perGap;
  }
  return { perGap, perSeg: retained };
}

/** Merge sorted gap, cluster and paint-op boundaries. Every cursor only moves
 * forward: O(code points + clusters + gaps + operations), including long runs
 * of consecutive spaces. Deltas are owned by the accepted line's gap plan. */
function retainedTextGeometry(
  segment: MeasuredTextPlanSegment,
  stretch: SegStretch | undefined,
  perGapPt: number,
): Readonly<{ clusters: readonly TextClusterLayout[]; paintOps: readonly TextPaintOp[] }> {
  if (!stretch || stretch.splitBefore.length === 0) {
    return { clusters: segment.clusters, paintOps: segment.basePaintOps };
  }
  const cuts = stretch.splitBefore;
  const deltas = stretch.gapDeltas;
  if (deltas && deltas.length !== cuts.length) {
    throw new Error('Internal paragraph justification has incomplete gap deltas');
  }
  const absoluteCuts: number[] = [];
  let cpIndex = 0;
  let utf16 = segment.range.start;
  let cutIndex = 0;
  for (const character of segment.text) {
    if (cuts[cutIndex] === cpIndex) {
      absoluteCuts.push(utf16);
      cutIndex += 1;
    }
    cpIndex += 1;
    utf16 += character.length;
  }
  if (cutIndex !== cuts.length || cuts.some((cut, index) =>
    cut <= 0 || (index > 0 && cut <= cuts[index - 1]!))) {
    throw new Error('Internal paragraph justification contains an invalid code-point cut');
  }

  let gapCursor = 0;
  let cumulativePt = 0;
  const clusters = segment.clusters.map(cluster => {
    const cut = absoluteCuts[gapCursor];
    if (cut !== undefined && cut < cluster.range.start) {
      throw new Error('Internal paragraph justification must split at shaped cluster boundaries');
    }
    if (cut === cluster.range.start) {
      cumulativePt += deltas?.[gapCursor] ?? perGapPt;
      gapCursor += 1;
    }
    return { ...cluster, offset: { ...cluster.offset, xPt: cluster.offset.xPt + cumulativePt } };
  });
  if (gapCursor !== absoluteCuts.length) {
    throw new Error('Internal paragraph justification must split at shaped cluster boundaries');
  }
  let cursor = segment.range.start;
  for (const operation of segment.basePaintOps) {
    if (operation.range.start !== cursor || operation.range.end <= cursor) {
      throw new Error('Internal paragraph justification has incomplete retained paint operations');
    }
    cursor = operation.range.end;
  }
  if (cursor !== segment.range.end || segment.basePaintOps.length === 0) {
    throw new Error('Internal paragraph justification has incomplete retained paint operations');
  }
  const baseOp = segment.basePaintOps[0]!;
  if (segment.basePaintOps.length === 1 && cuts.length === cpIndex - 1
    && cuts.every((cut, index) => cut === index + 1)
    && (!deltas || deltas.every(delta => delta === deltas[0]))) {
    // Preserve contextual shaping when uniform letter spacing can represent
    // every boundary (notably Japanese punctuation measured in context).
    return { clusters, paintOps: [{ ...baseOp,
      letterSpacingPt: baseOp.letterSpacingPt + (deltas?.[0] ?? perGapPt) }] };
  }
  const paintOps: TextPaintOp[] = [];
  let clusterCursor = 0;
  gapCursor = 0;
  cumulativePt = 0;
  for (const operation of segment.basePaintOps) {
    let start = operation.range.start;
    while (start < operation.range.end) {
      while (absoluteCuts[gapCursor] !== undefined && absoluteCuts[gapCursor]! <= start) {
        cumulativePt += deltas?.[gapCursor] ?? perGapPt;
        gapCursor += 1;
      }
      while (clusters[clusterCursor] && clusters[clusterCursor]!.range.start < start) clusterCursor += 1;
      const firstCluster = clusters[clusterCursor];
      if (!firstCluster || firstCluster.range.start !== start) {
        throw new Error('Internal paragraph justification is missing retained slice geometry');
      }
      const end = Math.min(operation.range.end, absoluteCuts[gapCursor] ?? operation.range.end);
      paintOps.push({
        ...operation,
        text: operation.text.slice(start - operation.range.start, end - operation.range.start),
        range: { start, end },
        offset: start === operation.range.start
          ? { ...operation.offset, xPt: operation.offset.xPt + cumulativePt }
          : firstCluster.offset,
      });
      start = end;
    }
  }
  return { clusters, paintOps };
}

/**
 * Keep RTL source coverage complete while preserving the trimmed word-shaped
 * operation used to anchor trailing whitespace on the physical leading edge.
 *
 * Internal justification may split a run immediately before its final space.
 * Trimming that preceding slice must therefore retain the removed whitespace
 * as an explicitly zero-ink source slice, or the immutable paint plan contains
 * an interior range hole.
 */
function retainedRtlPaintOperations(
  operations: readonly TextPaintOp[],
  clusters: readonly TextClusterLayout[],
): readonly TextPaintOp[] {
  return operations.flatMap((operation) => {
    const text = operation.text.trimEnd();
    if (text === '' || text.length === operation.text.length) return [operation];
    if (operation.sourceMapping === 'kashida') return [{ ...operation, text }];

    const trailingStart = operation.range.start + text.length;
    const trailingCluster = clusters.find((cluster) => cluster.range.start === trailingStart);
    const {
      inkBounds: _inkBounds,
      blockAxisInkBounds: _blockAxisInkBounds,
      ...zeroInkOperation
    } = operation;
    return [
      {
        ...operation,
        text,
        range: { ...operation.range, end: trailingStart },
      },
      {
        ...zeroInkOperation,
        text: operation.text.slice(text.length),
        range: { start: trailingStart, end: operation.range.end },
        offset: trailingCluster?.offset ?? operation.offset,
      },
    ];
  });
}

/** A placed operation is level-uniform; drawing it in its level's direction
 * lets Canvas resolve its neutrals and mirrored brackets as they resolve in
 * the whole text. */
function levelDirection(level: number): 'ltr' | 'rtl' {
  return level % 2 === 1 ? 'rtl' : 'ltr';
}

/** WORD_CONDENSED_SPACING_ADVANCE_FLOOR splits a segment's paint at floored
 * clusters, and Canvas resolves bidirectional order only inside one
 * `fillText`. Place the split operations as the single operation they replace
 * would have been drawn: UAX#9 levels of the painted text in the paint
 * direction (Canvas applies no higher-level overrides), then each L2 reversal
 * (highest level first, down to the lowest odd level) mirrors its contiguous
 * run of operations within the run's own span. Operations are level-uniform
 * (split at level changes). A floored cluster drawn alone at an odd level
 * keeps its glyph's trailing edge on the right-to-left pen, its drawn
 * advance behind it. Work is linear per level. */
function bidiPlacedOffsets(
  items: readonly Readonly<{ xPt: number; advancePt: number; drawnAdvancePt?: number; level: number }>[],
): number[] {
  const xs = items.map((item) => item.xPt);
  let order = items.map((_, index) => index);
  let highest = 0;
  let lowestOdd = Number.POSITIVE_INFINITY;
  for (const item of items) {
    highest = Math.max(highest, item.level);
    if (item.level % 2 === 1) lowestOdd = Math.min(lowestOdd, item.level);
  }
  for (let level = highest; level >= lowestOdd; level -= 1) {
    const next: number[] = [];
    let cursor = 0;
    while (cursor < order.length) {
      if (items[order[cursor]!]!.level < level) {
        next.push(order[cursor]!);
        cursor += 1;
        continue;
      }
      let end = cursor;
      let startPt = Number.POSITIVE_INFINITY;
      let endPt = Number.NEGATIVE_INFINITY;
      while (end < order.length && items[order[end]!]!.level >= level) {
        const index = order[end]!;
        startPt = Math.min(startPt, xs[index]!);
        endPt = Math.max(endPt, xs[index]! + items[index]!.advancePt);
        end += 1;
      }
      for (let member = end - 1; member >= cursor; member -= 1) {
        const index = order[member]!;
        xs[index] = startPt + endPt - xs[index]! - items[index]!.advancePt;
        next.push(index);
      }
      cursor = end;
    }
    order = next;
  }
  return items.map((item, index) => item.drawnAdvancePt !== undefined && item.level % 2 === 1
    ? xs[index]! + item.advancePt - item.drawnAdvancePt
    : xs[index]!);
}

/** Adds the joined pieces of tracked cursive operations (trackedCursivePieces)
 * to a segment's placed operations. The operations themselves, and all that
 * reads them, stay as they are. A run without its own tracking (text spread by
 * justification or the character grid alone) and w:fitText keep their
 * contextual paint. `authority` is the segment that holds the shaping request
 * (SourceSpaceCells). */
function withJoinedPieces(
  segment: MeasuredTextPlanSegment,
  authority: MeasuredTextPlanSegment,
  operations: readonly TextPaintOp[],
  clusters: readonly TextClusterLayout[],
  visibleEnd: number,
): readonly TextPaintOp[] {
  const { textLayoutService: service, textShapeRequest: request } = authority;
  const gridPt = segment.characterGridDeltaPt ?? 0;
  if (!service || !request || segment.fitText
    || !segment.basePaintOps.some((operation) => operation.letterSpacingPt !== gridPt)) return operations;
  const measure = (text: string, letterSpacingPt = 0) => {
    const probe = {
      ...sequenceProbeShapeRequest(request, text),
      fontSizePt: segment.fontSizePt, letterSpacingPt, measure: true, clusterGeometry: false,
    };
    const { spans, advancePt, inkBounds } = service.shapeDirected?.({ ...probe, baseDirection: 'rtl' })
      ?? service.shape(probe);
    // Only what the placement's own face draws can stand in for its text.
    return inkBounds && spans.every((span) => span.fontRoute.fingerprint === segment.fontRoute.fingerprint)
      ? { ...inkBounds, advancePt } : undefined;
  };
  const advances = operationVisibleAdvancesPt(operations, clusters, visibleEnd);
  return operations.map((operation, index) => {
    const { text, direction, scaleX, letterSpacingPt: pitchPt } = operation;
    const joinedPieces = pitchPt !== gridPt && hasCursiveJoining(text) ? trackedCursivePieces({
      text, direction, scaleX, measure,
      fontSizePt: segment.fontSizePt,
      // The clusters are those of the text before its kashidas.
      boxAdvancePt: operation.sourceMapping === 'kashida'
        ? segment.measuredWidthPt - clusters.reduce((sum, cluster) =>
            cluster.range.start >= visibleEnd ? sum + cluster.advancePt : sum, 0)
        : advances[index]!,
      spacingPt: (part) => textSpacingAdvance(part, gridPt, pitchPt - gridPt, pitchPt),
      elongated: operation.sourceMapping === 'kashida',
    }) : undefined;
    return joinedPieces ? { ...operation, joinedPieces } : operation;
  });
}

/** Per-operation visible advance from the retained clusters (both run in
 * source order; clusters from `visibleEnd` on are trailing whitespace). */
function operationVisibleAdvancesPt(
  operations: readonly TextPaintOp[],
  clusters: readonly TextClusterLayout[],
  visibleEnd: number,
): number[] {
  let cursor = 0;
  return operations.map((operation) => {
    let advancePt = 0;
    while (cursor < clusters.length && clusters[cursor]!.range.start < operation.range.end) {
      const cluster = clusters[cursor]!;
      if (cluster.range.start >= operation.range.start && cluster.range.start < visibleEnd) {
        advancePt += cluster.advancePt;
      }
      cursor += 1;
    }
    return advancePt;
  });
}

/** WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH paint of a segment the rule
 * adjusted (LayoutTextSeg.balancedRunSpacingAdjusted). Canvas gives one
 * `fillText` one letterSpacing. Where every cluster's effective spacing is
 * the same (every adjustment, the final one included, is `uniformPt`), the
 * segment paints exactly as a uniformly spaced one does on main: its
 * contextual operation, at that spacing. Otherwise its spacing varies and it
 * paints in groups of equal spacing ({@link textPlanSegment}). */
function balancedPaintSpacing(
  segment: Readonly<Pick<LayoutTextSeg, 'punctuationCompressions'>>,
  clusterEnds: readonly number[],
): Readonly<{ uniformPt: number }> | 'varying' {
  const entries = segment.punctuationCompressions ?? [];
  let at = 0;
  let uniformPt: number | undefined;
  for (const end of clusterEnds) {
    // An entry that is no cluster's end cannot be painted by one spacing.
    if (at < entries.length && entries[at]!.end < end) return 'varying';
    const adjustmentPt = entries[at]?.end === end ? entries[at++]!.adjustmentPt : 0;
    if (uniformPt === undefined) uniformPt = adjustmentPt;
    else if (adjustmentPt !== uniformPt) return 'varying';
  }
  return at === entries.length ? { uniformPt: uniformPt ?? 0 } : 'varying';
}

/** Splits each operation where the resolved level of a cluster's first
 * code unit differs from the previous cluster's. A part starts at its
 * cluster's pen: the operation's origin plus the advances before it. */
function splitAtLevelChanges(
  operations: readonly TextPaintOp[],
  clusters: readonly TextClusterLayout[],
  levels: Uint8Array,
  textStart: number,
  visibleEnd: number,
): readonly TextPaintOp[] {
  const result: TextPaintOp[] = [];
  let cursor = 0;
  for (const operation of operations) {
    while (cursor < clusters.length && clusters[cursor]!.range.start < operation.range.start) cursor += 1;
    let start = operation.range.start;
    let xPt = operation.offset.xPt;
    let penPt = xPt;
    for (; cursor < clusters.length && clusters[cursor]!.range.start < operation.range.end; cursor += 1) {
      const cluster = clusters[cursor]!;
      if (operation.naturalAdvancePt === undefined && cluster.range.start > start
        && cluster.range.start < visibleEnd
        && levels[cluster.range.start - textStart] !== levels[start - textStart]) {
        result.push({
          ...operation,
          text: operation.text.slice(start - operation.range.start, cluster.range.start - operation.range.start),
          range: { start, end: cluster.range.start },
          offset: { ...operation.offset, xPt },
        });
        start = cluster.range.start;
        xPt = penPt;
      }
      penPt += cluster.advancePt;
    }
    result.push(start === operation.range.start ? operation : {
      ...operation,
      text: operation.text.slice(start - operation.range.start),
      range: { start, end: operation.range.end },
      offset: { ...operation.offset, xPt },
    });
  }
  return result;
}

/** Whether placing split operations in `direction` can differ from logical
 * order: right-to-left paint, or right-to-left text inside left-to-right. */
function splitPaintNeedsBidi(text: string, direction: 'ltr' | 'rtl'): boolean {
  return direction === 'rtl' || hasStrongRtl(text);
}

/** {@link bidiPlacedOffsets} for a horizontal segment whose floored clusters
 * paint as their own operations. Visible operations are placed within the
 * visible extent; in right-to-left paint the origin has already moved past
 * trailing whitespace (`rtlLeadingGapPt`), whose zero-ink operations mirror
 * into that gap. */
function flooredVisualPaintOperations(
  operations: readonly TextPaintOp[],
  clusters: readonly TextClusterLayout[],
  text: string,
  textStart: number,
  direction: 'ltr' | 'rtl',
  visibleEnd: number,
  levelUniformSplit = false,
): readonly TextPaintOp[] {
  if (!levelUniformSplit
    && !operations.some((operation) => operation.naturalAdvancePt !== undefined)) return operations;
  const visibleText = text.slice(0, visibleEnd - textStart);
  if (!splitPaintNeedsBidi(visibleText, direction)) return operations;
  const levels = resolvedBidiLevels(visibleText, direction);
  // A balanced segment's operations are split further only where the
  // segment's own levels change in the direction it paints, then placed
  // in bidi order. Canvas shapes each level run apart anyway, so the
  // split loses no context; elsewhere an operation keeps its context.
  if (levelUniformSplit) operations = splitAtLevelChanges(operations, clusters, levels, textStart, visibleEnd);
  if (levelUniformSplit && operations.length < 2) return operations;
  // Placement needs level-uniform operations; any other split (inside a
  // cluster) keeps its logical order.
  if (levelUniformSplit && operations.some((operation) => {
    const from = operation.range.start - textStart;
    const to = Math.min(operation.range.end, visibleEnd) - textStart;
    for (let index = from + 1; index < to; index += 1) if (levels[index] !== levels[from]) return true;
    return false;
  })) return operations;
  const advances = operationVisibleAdvancesPt(operations, clusters, visibleEnd);
  const visible = operations.flatMap((operation, index) => operation.range.start < visibleEnd ? [index] : []);
  const placed = bidiPlacedOffsets(visible.map((index) => {
    const operation = operations[index]!;
    return {
      xPt: operation.offset.xPt,
      advancePt: advances[index]!,
      ...(operation.naturalAdvancePt !== undefined ? { drawnAdvancePt: operation.naturalAdvancePt } : {}),
      level: levels[operation.range.start - textStart]!,
    };
  }));
  let visibleEndPt = 0;
  for (const index of visible) {
    visibleEndPt = Math.max(visibleEndPt, operations[index]!.offset.xPt + advances[index]!);
  }
  let member = 0;
  return operations.map((operation) => {
    if (operation.range.start < visibleEnd) {
      return {
        ...operation,
        offset: { ...operation.offset, xPt: placed[member++]! },
        direction: levelDirection(levels[operation.range.start - textStart]!),
      };
    }
    return direction === 'rtl'
      ? { ...operation, offset: { ...operation.offset, xPt: visibleEndPt - operation.offset.xPt } }
      : operation;
  });
}

/** {@link bidiPlacedOffsets} for a vertical run. An unsplit sideways piece
 * paints as one contextual operation whose bidi order Canvas resolves; a
 * floored piece paints several operations (a maximal run of sideways
 * operations; pieces alternate draw mode), placed within the piece's visible
 * extent. Trailing whitespace keeps its origin, since the paint origin has
 * already moved past it. Upright and rotated cells keep their origins. */
function flooredVerticalPaintOperations(
  operations: readonly TextPaintOp[],
  clusters: readonly TextClusterLayout[],
  text: string,
  textStart: number,
  direction: 'ltr' | 'rtl',
  visibleEnd: number,
): readonly TextPaintOp[] {
  // Only the floored plan gives a sideways piece several operations.
  if (!operations.some((operation, index) => index > 0 && operation.glyphOrientation === 'sideways'
    && operations[index - 1]!.glyphOrientation === 'sideways')) return operations;
  const advances = operationVisibleAdvancesPt(operations, clusters, visibleEnd);
  const placed = [...operations];
  let index = 0;
  while (index < operations.length) {
    if (operations[index]!.glyphOrientation !== 'sideways') {
      index += 1;
      continue;
    }
    let end = index;
    while (end < operations.length && operations[end]!.glyphOrientation === 'sideways'
      && operations[end]!.range.start < visibleEnd) end += 1;
    const pieceStart = operations[index]!.range.start;
    const pieceText = end > index
      ? text.slice(pieceStart - textStart, operations[end - 1]!.range.end - textStart)
      : '';
    if (end - index > 1 && splitPaintNeedsBidi(pieceText, direction)) {
      const levels = resolvedBidiLevels(pieceText, direction);
      const members = operations.slice(index, end);
      const offsets = bidiPlacedOffsets(members.map((operation, member) => ({
        xPt: operation.offset.xPt,
        advancePt: advances[index + member]!,
        ...(operation.naturalAdvancePt !== undefined ? { drawnAdvancePt: operation.naturalAdvancePt } : {}),
        level: levels[operation.range.start - pieceStart]!,
      })));
      members.forEach((operation, member) => {
        placed[index + member] = {
          ...operation,
          offset: { ...operation.offset, xPt: offsets[member]! },
          direction: levelDirection(levels[operation.range.start - pieceStart]!),
        };
      });
    }
    index = Math.max(end, index + 1);
    while (index < operations.length && operations[index]!.glyphOrientation === 'sideways'
      && operations[index]!.range.start >= visibleEnd) index += 1;
  }
  return placed;
}

function sameDashPattern(
  left: readonly number[] | undefined,
  right: readonly number[] | undefined,
): boolean {
  if (left === undefined || right === undefined) return left === right;
  return left.length === right.length && left.every((value, index) => value === right[index]);
}

/** Decoration endpoints reconstruct the same retained run seam through
 * independent justification sums. Their combined binary64 roundoff is bounded
 * by the precision of both operands; this is not a visible layout tolerance. */
function sameCoordinateWithinFloatingPrecision(left: number, right: number): boolean {
  if (left === right) return true;
  const roundoffBound = Number.EPSILON
    * Math.max(1, Math.abs(left) + Math.abs(right));
  return Math.abs(left - right) <= roundoffBound;
}

function sameContinuousStyle(
  left: TextDecorationLayout,
  right: TextDecorationLayout,
): boolean {
  return left.kind === 'underline'
    && left.kind === right.kind
    && left.authoredStyle === right.authoredStyle
    && left.style === right.style
    && left.color === right.color
    && left.widthPt === right.widthPt
    && sameDashPattern(left.dashPatternPt, right.dashPatternPt);
}

function sameContinuousDecoration(
  left: TextDecorationLayout,
  right: TextDecorationLayout,
): boolean {
  return sameContinuousStyle(left, right)
    && sameCoordinateWithinFloatingPrecision(left.to.xPt, right.from.xPt);
}

function mergedContinuousDecoration(
  left: TextDecorationLayout,
  right: TextDecorationLayout,
  overSide = false,
): TextDecorationLayout {
  // The merged rule takes the outermost run's offset: the lowest one below a
  // horizontal line, the highest one on the over side
  // (`word-vertical-underline-over-side`).
  const yPt = overSide
    ? Math.min(left.from.yPt, right.from.yPt)
    : Math.max(left.from.yPt, right.from.yPt);
  const from = { xPt: left.from.xPt, yPt };
  const to = { xPt: right.to.xPt, yPt };
  const { path: _discardedPath, ...withoutPath } = left;
  return {
    ...withoutPath,
    from,
    to,
    ...(left.style === 'wavy'
      ? { path: retainedWavePath(from, to, left.widthPt, retainedWavePhase(left)) }
      : {}),
  };
}

function trimTerminalUnderline(
  decoration: TextDecorationLayout,
  trimPt: number,
): TextDecorationLayout {
  const retainedTrimPt = Math.min(
    trimPt,
    Math.max(0, decoration.to.xPt - decoration.from.xPt),
  );
  const from = decoration.from;
  const to = { ...decoration.to, xPt: decoration.to.xPt - retainedTrimPt };
  const { path: _discardedPath, ...withoutPath } = decoration;
  return {
    ...withoutPath,
    from,
    to,
    ...(decoration.style === 'wavy'
      ? { path: retainedWavePath(from, to, decoration.widthPt, retainedWavePhase(decoration)) }
      : {}),
  };
}

/** UTF-16 length of `text` without the trailing U+0020/U+3000 spaces that
 * hang under WORD_LINE_END_SPACE_HANGS. */
function hangingSpaceVisibleLength(
  text: string,
  hangs: (code: number) => boolean = (code) => code === 0x20 || code === 0x3000,
): number {
  // A backward scan: a trailing-anchored regex rescans interior space runs.
  let end = text.length;
  while (end > 0 && hangs(text.charCodeAt(end - 1))) end -= 1;
  return end;
}

/** `placement` without decoration over its text after `visible` UTF-16
 * units: the hanging line-end spaces of WORD_LINE_END_SPACE_HANGS. */
function withoutHangingSpaceDecoration(
  placement: TextPlacement,
  visible: number,
): TextPlacement {
  const trimPt = placement.clusters
    .filter((cluster) => cluster.range.start >= placement.range.start + visible)
    .reduce((sum, cluster) => sum + cluster.advancePt, 0)
    + (placement.ownedTrailingSlackPt ?? 0);
  if (trimPt <= 0) return placement;
  const kept = (decoration: TextDecorationLayout): boolean =>
    decoration.kind === 'overline';
  // A piece in several paints (paintSpans) holds a rule and a background per
  // stretch: each ends where the one rule of the same text in one run does.
  const endPt = placement.paintSpans
    ? placement.bounds.xPt + placement.advancePt + (placement.ownedTrailingSlackPt ?? 0) - trimPt
    : undefined;
  const decorations = visible === 0
    ? placement.decorations?.filter(kept)
    : endPt !== undefined
      ? placement.decorations?.filter((decoration) => kept(decoration) || decoration.from.xPt < endPt)
        .map((decoration) => kept(decoration) || decoration.to.xPt <= endPt
          ? decoration
          : trimTerminalUnderline(decoration, decoration.to.xPt - endPt))
      : placement.decorations?.map((decoration) => kept(decoration)
        ? decoration
        : trimTerminalUnderline(decoration, trimPt));
  const narrowed = (rect: LayoutRect): LayoutRect => endPt !== undefined && rect !== placement.highlightBounds
    ? { ...rect, widthPt: Math.max(0, Math.min(rect.xPt + rect.widthPt, endPt) - rect.xPt) }
    : { ...rect, widthPt: Math.max(0, rect.widthPt - trimPt) };
  // An empty list paints nothing; an absent one falls back to the bounds.
  const highlightFragments = visible === 0
    ? (placement.highlightFragments ? [] : undefined)
    : placement.highlightFragments?.map((fragment) => ({ ...fragment, rect: narrowed(fragment.rect) }));
  return {
    ...placement,
    ...(decorations ? { decorations } : {}),
    ...(highlightFragments ? { highlightFragments } : {}),
    ...(placement.highlightBounds ? { highlightBounds: narrowed(placement.highlightBounds) } : {}),
  };
}

/** `placement` with its decorations and highlight ending at `endPt` at the
 * latest: ulTrailSpace keeps hanging spaces decorated within the line's band
 * (WORD_LINE_END_SPACE_HANGS). */
function withDecorationClippedAt(placement: TextPlacement, endPt: number): TextPlacement {
  const clipped = (rect: LayoutRect): LayoutRect => rect.xPt + rect.widthPt > endPt
    ? { ...rect, widthPt: Math.max(0, endPt - rect.xPt) }
    : rect;
  return {
    ...placement,
    ...(placement.decorations ? {
      // A decoration wholly past the edge is dropped: a zero-width wave
      // path would still paint a vertical stroke.
      decorations: placement.decorations
        .filter((decoration) => decoration.from.xPt < endPt)
        .map((decoration) => decoration.to.xPt > endPt
          ? trimTerminalUnderline(decoration, decoration.to.xPt - endPt)
          : decoration),
    } : {}),
    ...(placement.highlightFragments ? {
      highlightFragments: placement.highlightFragments.map((fragment) => ({ ...fragment, rect: clipped(fragment.rect) })),
    } : {}),
    ...(placement.highlightBounds ? { highlightBounds: clipped(placement.highlightBounds) } : {}),
  };
}

/** TextPlacement.paintSpans of `placement` for the paints `spans`, read off
 * the piece's retained clusters (nothing is measured). A cluster takes the
 * span that holds its first character.
 *
 * `stretches`: where the clusters of one span stand, in order along the
 * line, from `bounds.xPt`. They tile [0, extentPt]: a cluster's stretch runs
 * from where it is painted to where the next one along the line is, the
 * first from the piece's start and the last to its end. A span of mixed
 * direction has several.
 */
function paintSpanStretches(
  placement: TextPlacement,
  spans: readonly Pick<PaintSpanPlan, 'range' | 'color' | 'background' | 'leadPt'>[],
  extentPt: number,
): Readonly<{
  stretches: readonly Readonly<{ span: number; fromPt: number; toPt: number }>[];
  /** By cluster: its span (ascending). */
  owners: readonly number[];
}> {
  const { clusters } = placement;
  const visual = visualClusters(placement);
  const shiftPt = placement.origin.xPt - placement.bounds.xPt;
  const owners: number[] = [];
  let span = 0;
  for (const cluster of clusters) {
    while (span < spans.length - 1 && spans[span]!.range.end <= cluster.range.start) span += 1;
    owners.push(span);
  }
  const startsPt = clusters.map((cluster, index) => {
    const startPt = visual ? visual.startsPt[index]! : cluster.offset.xPt + shiftPt;
    // (The lead lies on the left of a cluster painted left to right.)
    return index > 0 && owners[index - 1] !== owners[index] && visual?.odd[index] !== true
      ? startPt - (spans[owners[index]!]!.leadPt ?? 0)
      : startPt;
  });
  const alongLine = (left: number, right: number): number => startsPt[left]! - startsPt[right]! || left - right;
  const order = clusters.map((_, index) => index).sort(alongLine);
  const stretches: { span: number; fromPt: number; toPt: number }[] = [];
  order.forEach((cluster, at) => {
    const next = order[at + 1];
    const toPt = next === undefined ? extentPt : Math.max(0, Math.min(extentPt, startsPt[next]!));
    const last = stretches.at(-1);
    if (last?.span === owners[cluster]) last.toPt = Math.max(last.toPt, toPt);
    else stretches.push({ span: owners[cluster]!, fromPt: last?.toPt ?? 0, toPt: Math.max(last?.toPt ?? 0, toPt) });
  });
  return { stretches, owners };
}

/** `word-shifted-underline-geometry`: the underline of a superscript that
 * touches the underline of text on the baseline, in the same style, lies at
 * the place and has the thickness of that one, and keeps its colour.
 * `shifted`: the raised and lowered placements with an underline, by index.
 * `merged`: the rules were joined before and the adjacent ones have become one
 * since (coalesceAdjacentDecorations); a joined rule follows the height that
 * the one beside it took then. A rule that goes on past its superscript is the
 * line of the text after it and stays. */
function joinRaisedUnderlines(
  placements: ParagraphPlacement[],
  shifted: ReadonlyMap<number, 'super' | 'sub'>,
  merged?: Readonly<{ overSide: boolean }>,
): void {
  if (![...shifted.values()].includes('super')) return;
  type Rule = { index: number; joins: boolean; carries: boolean; strokes: TextDecorationLayout[] };
  const rules: Rule[] = [];
  placements.forEach((placement, index) => {
    if (placement.kind !== 'text' && placement.kind !== 'tab') return;
    const own: Rule[] = [];
    for (const decoration of placement.decorations ?? []) {
      if (decoration.kind !== 'underline') continue;
      // (Strokes of one rule start together.)
      const rule = own.find(({ strokes }) => strokes[0]!.from.xPt === decoration.from.xPt);
      if (rule) {
        rule.strokes.push(decoration);
        continue;
      }
      const endPt = merged && placement.kind === 'text'
        ? placement.bounds.xPt + placement.advancePt + (placement.ownedTrailingSlackPt ?? 0) : Infinity;
      const goesOn = decoration.to.xPt > endPt && !sameCoordinateWithinFloatingPrecision(decoration.to.xPt, endPt);
      own.push({
        index, joins: shifted.get(index) === 'super' && !goesOn, carries: !shifted.has(index) || goesOn, strokes: [decoration],
      });
    }
    rules.push(...own);
  });
  const join = (rule: Rule, beside: Rule | undefined, seamPt: number, besideSeamPt: number | undefined): void => {
    if (!rule.joins || rule.carries || !beside?.carries || besideSeamPt === undefined
      || beside.strokes.length !== rule.strokes.length
      || beside.strokes[0]!.authoredStyle !== rule.strokes[0]!.authoredStyle
      || (merged && beside.strokes[0]!.widthPt !== rule.strokes[0]!.widthPt)
      || !sameCoordinateWithinFloatingPrecision(seamPt, besideSeamPt)) return;
    const joined = rule.strokes.map((stroke, at): TextDecorationLayout => {
      const { from, widthPt, dashPatternPt, path } = beside.strokes[at]!;
      const yPt = !merged ? from.yPt
        : merged.overSide ? Math.min(from.yPt, stroke.from.yPt) : Math.max(from.yPt, stroke.from.yPt);
      const start = { xPt: stroke.from.xPt, yPt };
      const end = { xPt: stroke.to.xPt, yPt };
      return {
        ...stroke, from: start, to: end, widthPt,
        ...(dashPatternPt ? { dashPatternPt } : {}),
        ...(path ? { path: retainedWavePath(start, end, widthPt, retainedWavePhase(beside.strokes[at]!)) } : {}),
      };
    });
    const placement = placements[rule.index] as TextPlacement;
    placements[rule.index] = {
      ...placement,
      decorations: placement.decorations!.map((decoration) => joined[rule.strokes.indexOf(decoration)] ?? decoration),
    };
    rule.strokes = joined;
    rule.carries = true;
  };
  rules.forEach((rule, at) => join(rule, rules[at - 1], rule.strokes[0]!.from.xPt, rules[at - 1]?.strokes[0]!.to.xPt));
  for (let at = rules.length - 2; at >= 0; at -= 1) {
    join(rules[at]!, rules[at + 1], rules[at]!.strokes[0]!.to.xPt, rules[at + 1]!.strokes[0]!.from.xPt);
  }
}

/** Adjacent underlined source runs form one visual rule. Use a common
 * clearance below every glyph in the contiguous span; acquiring each run in
 * isolation instead creates stepped solid rules and restarts dash/wave phase
 * at source seams. Normalize the span before paint while keeping authored
 * style, color, and thickness boundaries intact.
 * `word-contiguous-underline-geometry` */
function coalesceAdjacentDecorations(placements: ParagraphPlacement[], overSide = false): void {
  type ActiveDecoration = Readonly<{
    placementIndex: number;
    decorationIndex: number;
    decoration: TextDecorationLayout;
  }>;
  let active: ActiveDecoration[] = [];
  placements.forEach((placement, placementIndex) => {
    if ((placement.kind !== 'text' && placement.kind !== 'tab') || !placement.decorations) {
      active = [];
      return;
    }
    const retained: TextDecorationLayout[] = [];
    const nextActive: ActiveDecoration[] = [];
    const consumed = new Set<ActiveDecoration>();
    const byY = (left: { from: PointPt }, right: { from: PointPt }) => left.from.yPt - right.from.yPt;
    for (const decoration of placement.decorations) {
      // Strokes of one multi-stroke rule (a double underline) continue
      // stroke by stroke: the n-th stroke across the line continues the n-th,
      // whatever the runs' offsets, and whichever side the rule lies on.
      // (Strokes of one rule start together: a piece in several paints may
      // hold the same rule again further along.)
      const rank = placement.decorations
        .filter((peer) => sameContinuousStyle(peer, decoration)
          && sameCoordinateWithinFloatingPrecision(peer.from.xPt, decoration.from.xPt))
        .sort(byY)
        .indexOf(decoration);
      const ranked = active
        .filter((candidate) => sameContinuousDecoration(candidate.decoration, decoration))
        .sort((left, right) => byY(left.decoration, right.decoration))[rank];
      const prior = ranked && !consumed.has(ranked) ? ranked : undefined;
      if (prior) {
        consumed.add(prior);
        const owner = placements[prior.placementIndex];
        if (!owner || (owner.kind !== 'text' && owner.kind !== 'tab') || !owner.decorations) {
          throw new Error('Continuous decoration owner left the retained line');
        }
        const ownerDecorations = [...owner.decorations];
        const merged = mergedContinuousDecoration(prior.decoration, decoration, overSide);
        ownerDecorations[prior.decorationIndex] = merged;
        placements[prior.placementIndex] = { ...owner, decorations: ownerDecorations };
        nextActive.push({ ...prior, decoration: merged });
      } else {
        const decorationIndex = retained.length;
        retained.push(decoration);
        nextActive.push({ placementIndex, decorationIndex, decoration });
      }
    }
    placements[placementIndex] = { ...placement, decorations: retained };
    active = nextActive;
  });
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
function inStretchOrder(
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
            base: segment.underline.base,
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
          leaderGlyphs: centeredLeaderGlyphOrigins({
            interval: bounds,
            baselinePt,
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
            base: retainedGeometry.base,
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
            // fixed line box. Highlighting
            // (§17.3.2.15) always hugs the selected font box.
            rect: style.highlight || !input.exactLineSpacing ? highlightBounds : {
              xPt,
              yPt: line.topPt,
              widthPt: widthPt + ownedTrailingSlackPt,
              heightPt: line.advancePt,
            },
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
            ...(span.highlight || !input.exactLineSpacing ? highlightBounds
              : { yPt: line.topPt, heightPt: line.advancePt }),
            xPt: xPt + stretch.fromPt, widthPt: stretch.toPt - stretch.fromPt,
          };
          if (span.background) fragments.push({ rect, color: span.background });
          if (!span.geometry) continue;
          for (const decoration of retainedTextDecorations({
            origin: { xPt: xPt + stretch.fromPt, yPt: geometryOrigin.yPt },
            advancePt: stretch.toPt - stretch.fromPt,
            base: span.geometry.base,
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

/** Gap placement is complete before retention. All downstream consumers see
 * one physical line (§17.3.1.33 spacing, §17.6.8 numbering, §17.3.1.44 widows).
 * Retain disjoint allocations solely for horizontal shading; source ranges,
 * placements and vertical allocation belong to their common physical line.
 * The union visits each fragment/placement once, with no measurement. */
/** Seal a fresh copy of retained lines. The copy's own new nodes are frozen;
 * every frozen node it holds must be an alias into `sources`. When each source
 * is a deeply frozen root (planLine seals every line it plans), those aliases
 * are not walked again, and the sealed copy becomes a root that the paragraph
 * freeze walk skips. Otherwise this is the ordinary deep freeze. */
function sealLineCopy(copy: LineLayout, sources: readonly LineLayout[]): LineLayout {
  const source = sources[0];
  return source && sources.every((line) => isDeepFrozenPlainDataRoot(line))
    ? deepFreezePlainDataWithFrozenAliases(copy, source) as LineLayout
    : deepFreezePlainData(copy) as LineLayout;
}

function retainPhysicalLines(fragments: readonly LineLayout[], physicalIds: readonly number[]): LineLayout[] {
  const lines: LineLayout[] = [];
  for (let start = 0; start < fragments.length;) {
    const first = fragments[start]!;
    let end = start + 1;
    while (end < fragments.length && physicalIds[end] === physicalIds[start]) end += 1;
    if (end === start + 1) lines.push(first);
    else {
      const group = fragments.slice(start, end);
      const { wrapBounds: _wrapBounds, justificationExpansionPt: _expansionPt, ...physical } = first;
      const justificationExpansionPt = group.reduce((sum, fragment) =>
        sum + (fragment.justificationExpansionPt ?? 0), 0);
      lines.push(sealLineCopy({
        ...physical,
        ...(justificationExpansionPt > 0 ? { justificationExpansionPt } : {}),
        ...(first.gridAfterLeadingPt === undefined ? {} : {
          gridAfterLeadingPt: group.reduce((leading, fragment) =>
            Math.min(leading, fragment.gridAfterLeadingPt ?? 0), first.gridAfterLeadingPt),
        }),
        range: { start: first.range.start, end: group.at(-1)!.range.end },
        bounds: unionLayoutRects(group.map(fragment => fragment.bounds))!,
        placements: group.flatMap(fragment => fragment.placements),
        wrapFragments: group.flatMap(fragment => fragment.wrapFragments
          ?? [fragment.wrapBounds ?? fragment.bounds]),
      }, group));
    }
    start = end;
  }
  return lines;
}

export function paragraphSliceAdvance(input: Pick<AcquiredParagraphLayoutInput,
  'continuation' | 'lines' | 'spacing' | 'flowBounds' | 'paragraphMark'>): number {
  const continuation = input.continuation;
  const start = continuation?.lineStart ?? 0;
  const end = continuation?.lineEnd ?? input.lines.length;
  if (start < 0 || end < start || end > input.lines.length) {
    throw new RangeError('Paragraph continuation line range is outside the retained lines');
  }
  const beforePt = continuation?.continuesFromPrevious ? 0 : input.spacing.beforePt;
  let advancePt = beforePt;
  for (let index = start; index < end; index += 1) {
    advancePt += retainedLineAdvanceContributionPt(input, index, start, beforePt);
  }
  if (input.lines.length === 0 && input.paragraphMark) {
    advancePt += finiteNonNegative(input.paragraphMark.bounds.heightPt, 'paragraphMark.heightPt');
  }
  if (!continuation?.continuesOnNext) advancePt += input.spacing.afterPt;
  return advancePt;
}

/** One retained line's share of a slice advance: its own advance plus the
 * gap above it (from the flow top for line 0, else from the previous line
 * when that line is inside the slice). Sole formula for slice advances. */
function retainedLineAdvanceContributionPt(
  input: Pick<AcquiredParagraphLayoutInput, 'lines' | 'flowBounds'>,
  index: number,
  start: number,
  beforePt: number,
): number {
  const line = input.lines[index];
  if (!line) return 0;
  let advancePt = 0;
  if (index === 0) {
    // A remeasured body continuation starts at lineStart 0 without space
    // before; wrap may still place its first line below the flow cursor.
    advancePt += Math.max(0, line.bounds.yPt - (input.flowBounds.yPt + beforePt));
  } else if (index > start) {
    const previous = input.lines[index - 1];
    advancePt += Math.max(0,
      line.bounds.yPt - ((previous?.bounds.yPt ?? line.bounds.yPt) + (previous?.advancePt ?? 0)));
  }
  return advancePt + finiteNonNegative(line.advancePt, 'line.advancePt');
}

/**
 * Exact advance index for continuing prefixes of a retained paragraph:
 * `index[e]` equals `sliceParagraphLayout(layout, { lineStart: 0, lineEnd: e,
 * continuesFromPrevious, continuesOnNext: true }).advancePt` for 1 <= e <=
 * lines.length (`index[0]` is the leading space alone). One linear pass over
 * the same per-line formula lets pagination read prefix charges without
 * materialising a slice per candidate. A completed fragment still owns its
 * trailing spacing through its own advance.
 */
export function paragraphContinuingPrefixAdvancesPt(
  layout: Pick<ParagraphLayout, 'lines' | 'flowBounds' | 'spacing'>,
  continuesFromPrevious: boolean,
): readonly number[] {
  const beforePt = continuesFromPrevious ? 0 : layout.spacing.beforePt;
  const index = [beforePt];
  for (let line = 0; line < layout.lines.length; line += 1) {
    index.push(index[line]! + retainedLineAdvanceContributionPt(layout, line, 0, beforePt));
  }
  return index;
}

/**
 * Finalizes the parser-independent paragraph acquisition snapshot. All coordinates
 * are scale-1 points; subsequent Canvas paint is a pure viewport transform.
 */
/** `word-vertical-underline-over-side`: reflect each underline across the
 * centre of its own font box, onto the logical side that the line's paint
 * frame turns to the physical right (the over side of a vertical line).
 * Strikethrough and overline keep their geometry. */
function overSideUnderlines(
  decorations: readonly TextDecorationLayout[] | undefined,
  centrePt: number,
): readonly TextDecorationLayout[] | undefined {
  return decorations?.map((decoration) => (
    decoration.kind !== 'underline' ? decoration : {
      ...decoration,
      from: { ...decoration.from, yPt: 2 * centrePt - decoration.from.yPt },
      to: { ...decoration.to, yPt: 2 * centrePt - decoration.to.yPt },
      ...(decoration.path ? {
        path: decoration.path.map((point) => ({ ...point, yPt: 2 * centrePt - point.yPt })),
      } : {}),
    }
  ));
}

/** `word-vertical-underline-over-side`: upright vertical lines whose paint
 * frame (section frame x line frame) turns the logical top to the physical
 * right. */
function underlinesOverSide(
  environment: Pick<ParagraphMeasurementEnvironment, 'verticalCJK' | 'verticalPageFrame' | 'pageWritingMode'>,
): boolean {
  return environment.verticalCJK === true
    && logicalBlockStartIsPhysicalRight(environment.pageWritingMode, linesBlockReflected(environment));
}

/** Whether a paragraph's lines carry the block-reflected line frame
 * (`word-section-tblrv-line-strip`): those laid out in a vertical-lr page
 * frame. */
function linesBlockReflected(
  environment: Pick<ParagraphMeasurementEnvironment, 'verticalPageFrame' | 'pageWritingMode'>,
): boolean {
  return environment.verticalPageFrame === true && environment.pageWritingMode === 'vertical-lr';
}

export function layoutParagraph(input: AcquiredParagraphLayoutInput, frozenSource?: ParagraphLayout): ParagraphLayout {
  return finalizeParagraphLayout(input, frozenSource);
}

/** Slice construction supplies only admitted/rebased lines, while the original
 * vector remains the authority for absolute source ranges and advance.
 * `sealProcessed` seals the result in place as processed plain data with
 * engine provenance. Only a graph the engine itself built may take it:
 * projectAcquiredParagraph in an engine-issued acquisition, and
 * sliceParagraphLayout of such a paragraph at an engine continuation. Every
 * other caller stays on the freeze-only path, whose brand never vouches for
 * plain data, so a snapshot of its root still copies it. */
function finalizeParagraphLayout(input: AcquiredParagraphLayoutInput, frozenSource?: ParagraphLayout,
  selectedLines?: readonly LineLayout[], sealProcessed = false): ParagraphLayout {
  const lineStart = input.continuation?.lineStart ?? 0;
  const lineEnd = input.continuation?.lineEnd ?? input.lines.length;
  const lines = selectedLines ?? input.lines.slice(lineStart, lineEnd);
  const advancePt = input.continuation
    ? paragraphSliceAdvance(input)
    : finiteNonNegative(input.flowBounds.heightPt, 'flowBounds.heightPt');
  const node: ParagraphLayout = {
    kind: 'paragraph',
    id: input.id,
    source: input.source,
    ...(input.paragraphId !== undefined ? { paragraphId: input.paragraphId } : {}),
    ...(input.lineFrame ? { lineFrame: input.lineFrame } : {}),
    flowDomainId: input.flowDomainId,
    ordinaryFlow: input.ordinaryFlow,
    ...(input.styleId !== undefined ? { styleId: input.styleId } : {}),
    ...(input.bookmarkStarts?.length
      ? { bookmarkStarts: input.bookmarkStarts }
      : {}),
    flowBounds: { ...input.flowBounds, heightPt: advancePt },
    inkBounds: input.inkBounds,
    ...(input.clipBounds ? { clipBounds: input.clipBounds } : {}),
    advancePt,
    spacing: input.spacing,
    contextualSpacing: input.contextualSpacing ?? false,
    ...(input.additiveParagraphGap ? { additiveParagraphGap: true as const } : {}),
    lines,
    borders: input.borders,
    ...(input.shading ? { shading: input.shading } : {}),
    resources: input.resources,
    drawings: input.drawings,
    textBoxes: input.textBoxes,
    events: input.events,
    exclusions: input.exclusions,
    ...(input.cellContainmentBounds
      ? { cellContainmentBounds: input.cellContainmentBounds }
      : {}),
    ...(input.anchorCollisions?.length
      ? { anchorCollisions: input.anchorCollisions }
      : {}),
    ...(input.anchorFrames ? { anchorFrames: input.anchorFrames } : {}),
    ...(input.paragraphMark ? { paragraphMark: input.paragraphMark } : {}),
    ...(input.continuation ? { continuation: input.continuation } : {}),
  };
  if (sealProcessed) {
    return frozenSource
      ? sealEngineDerivedPlainData(node, 'ParagraphLayout', [frozenSource], true)
      : sealEngineBuiltPlainData(node, 'ParagraphLayout');
  }
  if (frozenSource) {
    // Continuation metadata is the only retained object supplied by this call
    // rather than inherited from the already sealed acquired paragraph.
    if (input.continuation) deepFreezePlainData(input.continuation);
    return deepFreezePlainDataWithFrozenAliases(node, frozenSource);
  }
  return deepFreezePlainData(node);
}

export interface ParagraphAcquisitionOptions {
  readonly id: string;
  readonly source: SourceRef;
  readonly flowDomainId: string;
  readonly ordinaryFlow: boolean;
  readonly context: ParagraphLayoutContext;
  readonly placement: MeasurementPlacement;
  readonly measurer: TextMeasurer;
  readonly environment: ParagraphMeasurementEnvironment;
  readonly exclusions: readonly WrapExclusion[];
  /** Effective prior DrawingML objects in this flow domain. */
  readonly anchorCollisions?: readonly DrawingMLCollisionEntryPt[];
  /** `word-vertical-section-upright-block-table`: the page's upright block
   * tables, and the boxes of tables planned after this paragraph that its
   * drawings have to clear as well. A wrapped drawing the paragraph anchors
   * is moved along the inline axis to lie below every such box it would
   * cover (uprightDrawingMovePt); how that move and the
   * paragraph's own anchor reflow are resolved together is stated at
   * AnchorReflowMoves. */
  readonly uprightTables?: Readonly<{
    index: UprightBlockPageIndex | undefined;
    planned?: readonly LayoutRect[];
    /** How far past a table's far edge a drawing moved along the block
     * axis lies (UprightDrawingLimits.tableClearancePt). */
    clearancePt: number;
  }>;
  /** Set by acquireParagraphResult only, for one reflow pass. */
  readonly anchorReflowMoves?: AnchorReflowMoves;
  /** Set by acquireParagraphResult only: the exclusions the pass measured
   * its lines against, when an upright block table's is among them
   * (planMeasuredLines). */
  readonly uprightTableWrapExclusions?: readonly WrapExclusion[];
  /** Present only while acquiring a paragraph hosted by a table cell. */
  readonly anchorCellBounds?: LayoutRect;
  /** The authored content height of that cell (0 when it has none): the
   * height of the cell box a horizontal-section layoutInCell anchor aligns
   * in before the anchor grows it to its own extent
   * (`word-layout-in-cell-reference-box`). Null when the cell has no cell
   * box (table-acquisition.ts layoutInCellAnchorCellHeightPt). */
  readonly anchorCellContentHeightPt?: number | null;
  /** The cell is a fragment of a row split across pages: an overlay keeps
   * the frames it had before `word-layout-in-cell-reference-box`. */
  readonly anchorCellSplitRow?: boolean;
  /** The cell is in a row of exact height (WORD_ROTATED_CELL_FLOATING_PICTURE). */
  readonly anchorCellExactRow?: boolean;
  /** WORD_STORY_VML_PAGE_POSITION: the bottom of the body text area above
   * the page's notes, the bottom of the margin frame of a page-positioned
   * note shape. Present only for a body paragraph hosting one. */
  readonly storyAnchorMarginBottomPt?: number;
  /** The same frame for markup-only note shapes carried by a body paragraph. */
  readonly carriedNoteMarginBottomPt?: number;
  /** Effective enclosing fill, retained only for automatic text-color resolution. */
  readonly containerShading?: string | null;
  /** Layout-owned §17.3.1.7 edge selection for adjacent/sliced border boxes. */
  readonly paragraphBorderEdges?: ParagraphBorderEdges;
  /** Positioned frame members use centered strokes and their own gap model. */
  readonly frameGroupMember?: true;
  /** Final flow reservation; may exceed w:after when a bottom border owns more space. */
  readonly trailingExtentPt?: number;
  /** The measurement starts after a consumed line boundary on another flow slice. */
  readonly continuesFromPrevious?: boolean;
  /** Exact paragraph occurrence offset corresponding to the continuation boundary. */
  readonly sourceRangeStart?: number;
  readonly anchorFrames?: Readonly<Pick<
    AnchorReferenceFramesInput,
    'page' | 'margin' | 'column' | 'pageParity' | 'pageBandDistances'
  >>;
  /** The side margins of the section the page opens with, where they are not
   * those of `anchorFrames` (word-page-anchor-region-registration). */
  readonly pageOpeningMargins?: Readonly<{ marginLeft: number; marginRight: number }>;
  /** Real page and enclosing column frames for page-positioned story VML. */
  readonly storyAnchorFrames?: ParagraphAcquisitionOptions['anchorFrames'];
  readonly acquireCompleteStory?: CompleteTextBoxStoryAcquirer;
  /**
   * The translation from this paragraph's coordinates to the coordinates of
   * its `anchorFrames` page that its host-following content still receives,
   * when its acquisition knows it: none for a body paragraph, its band for a
   * header, footer or note story given one. Absent (a table cell, whose page
   * position only pagination knows) the page frames of its drawings' text box
   * stories are unknown. Page-owned drawing axes never receive it.
   * `cellContentTopPt` is the block translation of a table cell's content
   * top, which an overlay placed from it receives instead of `yPt`
   * (DrawingLayout.anchorLayer.cellTopVertical).
   */
  readonly hostFlowPageTranslationPt?: Readonly<{ xPt: number; yPt: number; cellContentTopPt?: number }>;
  /** WORD_HEADER_ANCHOR_WRAP, set for a paragraph of a header or footer: the block
   * translation its flow still receives, through which the exclusion of a
   * page-placed drawing is stated in the story; or the drawings that the text
   * of the story is laid out over (DocxCompatProfile.headerTextOverDrawings). */
  readonly headerWrapBand?: number | 'before-mode15' | 'every';
  /**
   * The page frames that translation reaches, when they are not the
   * `anchorFrames` page: in a text box story, the destination page carried
   * into the coordinates its page-owned anchor axes keep
   * (story-page-frames.ts storyAnchorPageFrames). Null where that story has
   * no page frames (its box's placement carries no page band into it, or it
   * is laid out before its box is placed): its drawings' text box stories
   * then get none either.
   */
  readonly hostPageFrames?: StoryPageFrames | null;
  /** WORD_MODE14_TIGHT_ANCHOR_LINE_REWRAP decisions, keyed by anchor
   * occurrence: the host line top whose layout ignores that object. */
  readonly anchorLineExemptions?: ReadonlyMap<string, number>;
  /** WORD_LATER_ANCHOR_EARLIER_LINE_WRAP: carried first-placement object
   * frames keyed by anchor occurrence. */
  readonly frozenAnchorFrames?: ReadonlyMap<string, LayoutRect>;
  /** `word-vertical-section-upright-block-table`: the frames of the
   * drawings pinned for this layout of their page, by occurrence. A pinned
   * drawing lies there and is not moved for a table or another drawing. */
  readonly pinnedAnchorFrames?: ReadonlyMap<string, LayoutRect>;
  /** Cell-grid wrap preserves an empty carrier's insertion reference while
   * its paragraph flow is admitted below the grid. Paragraph-local points. */
  readonly paragraphAnchorReferenceDeltaPt?: number;
  /** WORD_HOST_FLOAT_BOTTOM_MARGIN_DEFERRAL: anchor occurrences whose line
   * moves to a later region. Their objects take no part in this acquisition's
   * text wrap, so the lines left behind do not wrap around them. */
  readonly deferredAnchorOccurrenceIds?: ReadonlySet<string>;
  /** WORD_HOST_FLOAT_BOTTOM_MARGIN_DEFERRAL: anchor occurrences raised by
   * this many points so that they end at the body bottom. */
  readonly hostAnchorLiftsPt?: ReadonlyMap<string, number>;
}

function runSource(source: SourceRef, runIndex: number): SourceRef {
  return { ...source, path: [...source.path, runIndex] };
}

function shapePlanDiagnostics(
  plan: ShapeDrawingPlanResult,
  source: SourceRef,
): readonly LayoutDiagnostic[] {
  const diagnostics = plan.diagnostics ?? [];
  if (diagnostics.length === 0) return Object.freeze([]);
  const retainedSource = Object.freeze({
    ...source,
    path: Object.freeze([...source.path]),
  });
  return Object.freeze(diagnostics.map((diagnostic) => Object.freeze({
    ...diagnostic,
    source: retainedSource,
  })));
}

function chartResourceKey(source: SourceRef): string {
  return canonicalChartResourceKey(source);
}

function unavailableDrawingId(source: SourceRef, runIndex: number): string {
  return stableFingerprint('unavailable-drawing', runSource(source, runIndex));
}

function unavailableDrawingDiagnostic(
  resourceKind: 'image' | 'chart',
  source: SourceRef,
): LayoutDiagnostic {
  return Object.freeze({
    code: 'MISSING_RESOURCE',
    severity: 'warning',
    source: Object.freeze({
      ...source,
      path: Object.freeze([...source.path]),
    }),
    message: `Drawing ${resourceKind} resource is unavailable`,
  });
}

function fieldDependency(run: Extract<DocRun, { type: 'field' }>): TextPlacement['dependency'] {
  const paginationDependency = paginationFieldDependency(run);
  if (paginationDependency) return paginationDependency;
  if (/^date$/i.test(run.fieldType)) return 'date';
  if (/^time$/i.test(run.fieldType)) return 'time';
  return 'document';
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

function sourceRunIndex(segment: { sourceRunIndex?: number }): number | undefined {
  return segment.sourceRunIndex;
}

function selectedFaceSourceMetrics(
  segment: LayoutTextSeg,
): Readonly<{ ascentPt: number; descentPt: number }> | undefined {
  if (!segment.textLayoutService || !segment.textShapeRequest) return undefined;
  // A native reserved-separator participant retains the sides of its bounded
  // probe, in points, at the same effective metric size as its line box
  // (pass-operations performTextSegmentBox); generic metric-only hosts keep
  // their existing request.
  const shape = segment.metricOnly && segment.metricProbeText
    ? segment.textLayoutService.shape({
        ...independentTextShapeRequest(segment.textShapeRequest, segment.metricProbeText),
        fontSizePt: segment.smallCaps && !segment.vertAlign
          ? segment.fontSize : calcEffectiveFontPx(segment, 1),
        measure: true,
        clusterGeometry: false,
      })
    : segment.textLayoutService.shape({
        ...segment.textShapeRequest,
        measure: true,
      });
  return { ascentPt: shape.ascentPt, descentPt: shape.descentPt };
}

const HIGHLIGHT_COLOR_HEX: Readonly<Record<string, string>> = Object.freeze({
  yellow: '#FFFF00', cyan: '#00FFFF', green: '#00FF00', magenta: '#FF00FF',
  blue: '#0000FF', red: '#FF0000', darkBlue: '#000080', darkCyan: '#008080',
  darkGreen: '#008000', darkMagenta: '#800080', darkRed: '#800000',
  darkYellow: '#808000', darkGray: '#808080', lightGray: '#C0C0C0',
  black: '#000000', white: '#FFFFFF',
});

function retainedHighlightColor(value: string): string {
  if (value.startsWith('#')) return value;
  return ownValue(HIGHLIGHT_COLOR_HEX, value) ?? '#FFFF00';
}

/** Canvas-space baseline offset for run-level vertical positioning.
 * ECMA-376 Part 1 §17.3.2.42 requires superscript/subscript above/below the
 * default baseline; the exact Office displacement is isolated as compatibility. */
function retainedBaselineOffsetPt(segment: LayoutTextSeg): number {
  const verticalAlignRaisePt = wordRunVerticalAlignRaisePt(
    segment.vertAlign,
    segment.fontSize,
  );
  const raisePt = verticalAlignRaisePt
    + (segment.lineRelativePosition ?? segment.position ?? 0);
  return raisePt === 0 ? 0 : -raisePt;
}

/** The paint of `run` as its segments carry it (segment-builder.ts
 * pushSegmentPiece assigns the same values): what text-sequence.ts paintKey
 * compares, and the markup of its revision. */
function runPaint(
  run: import('./text.js').ParagraphTextBearingRun,
  view: Parameters<typeof trackChangeMarkup>[1],
): Pick<LayoutTextSeg,
  'color' | 'colorAuto' | 'background' | 'highlight' | 'underline' | 'underlineStyle' | 'underlineColor'
  | 'strikethrough' | 'doubleStrikethrough' | 'trackChangesMarkup'> {
  return {
    trackChangesMarkup: trackChangeMarkup(run, view),
    color: run.color, colorAuto: run.colorAuto ?? false, background: run.background ?? null,
    highlight: run.highlight ?? null, underline: run.underline, underlineStyle: run.underlineStyle,
    underlineColor: run.underlineColor, strikethrough: run.strikethrough,
    doubleStrikethrough: run.doubleStrikethrough ?? false,
  };
}

/** FORMATTING_SEAM_NO_BREAK: the stretches of a segment's text that take
 * one paint each, from the runs that own its text (`owners`, in source
 * order): undefined where the segment's own run paints all of it. Runs
 * that differ only in paint are one text sequence, so the segment was
 * shaped, fitted and broken as one run's text; only here does each run's
 * text get its own paint back. */
function paintStretches(
  segment: LayoutTextSeg,
  paragraph: ParagraphLayoutSource,
  owners: TextPlacement['sourceRuns'],
  view: Parameters<typeof trackChangeMarkup>[1],
): Readonly<{ start: number; end: number; runIndex: number;
  run: import('./text.js').ParagraphTextBearingRun }>[] | undefined {
  if (!owners) return undefined;
  const own = sourceRunIndex(segment);
  const keyOf = (run: import('./text.js').ParagraphTextBearingRun): string => {
    const markup = trackChangeMarkup(run, view);
    return markup ? `${paintKey(run)}\n${JSON.stringify(markup)}` : paintKey(run);
  };
  const stretches: { start: number; end: number; runIndex: number; key: string | undefined;
    run: import('./text.js').ParagraphTextBearingRun }[] = [];
  for (const owner of owners) {
    if (owner.range.end <= owner.range.start) continue;
    const run = paragraph.runs[owner.sourceRunIndex];
    if (run?.type !== 'text' && run?.type !== 'field') return undefined;
    const last = stretches.at(-1);
    if (!last) {
      stretches.push({ ...owner.range, runIndex: owner.sourceRunIndex, key: undefined, run });
      continue;
    }
    // (Keys are built from the second owner on: most segments have one.)
    last.key ??= keyOf(last.run);
    const key = keyOf(run);
    if (key === last.key) last.end = owner.range.end;
    else stretches.push({ ...owner.range, runIndex: owner.sourceRunIndex, key, run });
  }
  return stretches.length > 1 || (stretches.length === 1 && stretches[0]!.runIndex !== own) ? stretches : undefined;
}

/** Automatic text contrasts with the colour actually visible behind it: a
 * highlight (§17.3.2.15) paints over the run shading (§17.3.2.32). A shown
 * revision replaces both (`word-track-change-decoration`). */
function retainedTextColor(
  segment: Pick<LayoutTextSeg, 'color' | 'colorAuto' | 'highlight' | 'background' | 'trackChangesMarkup'>,
  typography: RunTypographyAcquisitionInput | undefined,
): TextPlacement['color'] {
  if (segment.trackChangesMarkup) return { kind: 'explicit', color: segment.trackChangesMarkup.color };
  const autoBackground = segment.highlight
    ? retainedHighlightColor(segment.highlight)
    : segment.background ? `#${segment.background}` : undefined;
  // `word-auto-text-contrast-effective-background`: on an auto-fill pattern
  // composite (and nothing painted over it) automatic text takes Word's
  // docx-037 colour; every other background keeps the shared picker.
  const autoFillContrast = !segment.color && !segment.highlight
    && typography?.autoFillShading === true && autoBackground !== undefined;
  return segment.color
    ? { kind: 'explicit', color: `#${segment.color}` }
    : autoFillContrast
      ? { kind: 'explicit', color: wordAutoTextColor(autoBackground) }
      : segment.colorAuto
        ? { kind: 'auto', ...(autoBackground ? { background: autoBackground } : {}) }
        : { kind: 'default' };
}

function textPlacement(
  segment: LayoutTextSeg,
  paragraph: ParagraphLayoutSource,
  sourceOffset: number,
  xPt: number,
  baselinePt: number,
  topPt: number,
  heightPt: number,
  /** The line's pieces of the ruby run `segment` starts, as placed. */
  rubyPieces?: readonly LayoutTextSeg[],
  /** The run whose paint `segment` carries, where it is not the segment's
   * own (paintSpanPlan): the paint inputs retained typography holds are
   * read from it. */
  paintRunIndex?: number,
): TextPlacement | import('./types.js').AnchorHostPlacement {
  const runIndex = sourceRunIndex(segment);
  const run = runIndex === undefined ? undefined : paragraph.runs[runIndex];
  const typography = retainedTypographyInput(paintRunIndex === undefined ? run : paragraph.runs[paintRunIndex]);
  if (segment.metricOnly) {
    const sourceMetrics = selectedFaceSourceMetrics(segment);
    return {
      kind: 'anchor-host',
      ...(run?.type === 'text' && (run.noteRef?.kind === 'footnote' || run.noteRef?.kind === 'endnote')
        ? { noteReference: { kind: run.noteRef.kind, id: run.noteRef.id } } : {}),
      range: { start: sourceOffset, end: sourceOffset },
      bounds: { xPt, yPt: topPt, widthPt: 0, heightPt },
      baselinePt,
      ...(sourceMetrics ? { sourceMetrics } : {}),
    };
  }
  const color = retainedTextColor(segment, typography);
  const fontRoute = segment.fontRoute ?? createCanvasFontRoute(
    segment.fontFamily ? quoteCssFontFamily(segment.fontFamily) : 'sans-serif',
    segment.fontFamily ? 'native' : 'generic',
  );
  const rubyRaisePt = typography?.ruby?.raisePt.status === 'valid'
    ? typography.ruby.raisePt.value ?? undefined
    : segment.ruby?.hpsRaisePt;
  // WORD_RUBY_ALIGN_PLACEMENT: the guide paints from the ruby run's one cell
  // geometry, the same units and raise its line measured.
  const rubyCell = segment.ruby && segment.textLayoutService && segment.textShapeRequest
    ? rubyCellOf(segment)?.cell : undefined;
  const rubyScale = rubyCell?.scale ?? 1;
  const rubyOriginsPx = rubyCell && rubyGuideOriginsPx(rubyPieces ?? [segment], rubyCell);
  const baselineOffsetPt = retainedBaselineOffsetPt(segment);
  // The guide follows its positioned base (WORD_POSITIONED_RUN_LINE_BOX); a
  // horizontal guide does not follow the base's vertAlign.
  const rubyBaselineOffsetPt = rubyCell && rubyUsesVerticalLine(segment) ? baselineOffsetPt
    : 0 - (segment.lineRelativePosition ?? segment.position ?? 0);
  // WORD_RUBY_ALIGN_PLACEMENT: a rightVertical column stands at its axis,
  // its top half its length above the centre of the base's font box.
  const rubyColumn = rubyCell?.column;
  const rubyColumnBox = rubyColumn ? segment.selectedFaceFontBox : undefined;
  if (rubyColumn && !rubyColumnBox) {
    throw new Error('A rightVertical ruby column requires the base face font box');
  }
  const rubyColumnTopPt = rubyColumn && rubyColumnBox
    ? baselineOffsetPt - (rubyColumnBox.ascentPt - rubyColumnBox.descentPt) / 2 - rubyColumn.lengthPx / rubyScale / 2
    : 0;
  const rubyPaintOps: RetainedGlyphPaintOperation[] | undefined = rubyCell && rubyOriginsPx
    ? rubyCell.units.map((unit, index) => ({
        text: unit.text,
        origin: rubyColumn
          ? { xPt: rubyColumn.axisPx / rubyScale, yPt: rubyColumnTopPt + rubyOriginsPx[index]! / rubyScale }
          : { xPt: rubyOriginsPx[index]! / rubyScale, yPt: rubyBaselineOffsetPt - rubyCell.raisePx / rubyScale },
        ...(rubyColumn ? { turnedColumn: true as const } : {}),
        advancePt: unit.advancePx / rubyScale,
        fontRoute: unit.fontRoute,
        fontSizePt: segment.ruby!.fontSizePt,
        fontWeight: unit.fontWeight,
        fontStyle: unit.fontStyle,
        color,
        ...(unit.kerning ? { kerning: unit.kerning } : {}),
        ...(unit.faceBoxPx ? { faceBoxPt: {
          ascentPt: unit.faceBoxPx.ascentPx / rubyScale, descentPt: unit.faceBoxPx.descentPx / rubyScale,
        } } : {}),
        ...(unit.orientation ? { glyphOrientation: unit.orientation } : {}),
        ...(unit.verticalFeature ? { verticalFeature: true as const } : {}),
        ...(unit.drawOffsetPx ? { glyphOffsetPt: {
          xPt: unit.drawOffsetPx.xPt / rubyScale, yPt: unit.drawOffsetPx.yPt / rubyScale,
        } } : {}),
      }))
    : undefined;
  const sourceEnd = sourceOffset + logicalTextSegmentLength(segment);
  return {
    kind: 'text',
    text: segment.text,
    ...(segment.optionalHyphenGlyph ? { optionalHyphenGlyph: true as const } : {}),
    ...(segment.semanticSlotSpans ? { semanticSlotSpans: segment.semanticSlotRange
      ? sliceSemanticSlotSpans(segment.semanticSlotSpans,
        segment.semanticSlotRange.start, segment.semanticSlotRange.end)
      : segment.semanticSlotSpans } : {}),
    ...(runIndex === undefined ? {} : { sourceRunIndex: runIndex }),
    ...(run?.type === 'field' ? { role: 'field-result' as const, dependency: fieldDependency(run) } : {}),
    ...(run?.type === 'text'
      && (run.noteRef?.kind === 'footnote' || run.noteRef?.kind === 'endnote')
      ? { noteReference: { kind: run.noteRef.kind, id: run.noteRef.id } }
      : {}),
    range: { start: sourceOffset, end: sourceEnd },
    origin: { xPt, yPt: baselinePt + baselineOffsetPt },
    bounds: { xPt, yPt: topPt, widthPt: segment.measuredWidth, heightPt },
    advancePt: segment.measuredWidth,
    clusters: [{
      range: { start: sourceOffset, end: sourceEnd },
      offset: { xPt: 0, yPt: 0 },
      advancePt: segment.measuredWidth,
    }],
    color,
    fontRoute,
    fontSizePt: calcEffectiveFontPx(segment, 1),
    fontWeight: segment.bold ? 700 : 400,
    fontStyle: segment.italic ? 'italic' : 'normal',
    direction: segment.rtl ? 'rtl' : 'ltr',
    ...(segment.verticalRun ? { writingMode: 'vertical-rl' as const } : {}),
    ...(segment.charSpacing !== undefined ? { characterSpacingPt: segment.charSpacing } : {}),
    ...(segment.charScale !== undefined ? { characterScale: segment.charScale } : {}),
    ...(segment.fitTextRegionIndex !== undefined ? { fitText: {
      regionIndex: segment.fitTextRegionIndex,
      perGapPt: segment.fitTextPerGapPx ?? 0,
      trailingPadPt: segment.fitTextTrailingPadPx ?? 0,
    } } : {}),
    kerning: (segment.textShapeRequest?.kerning ?? wordKerningApplies(segment.fontSize, segment.kerning))
      || wordArabicTextKerned(segment.text),
    ...(segment.position !== undefined ? { positionPt: segment.position } : {}),
    ...(segment.vertAlign ? { verticalAlign: segment.vertAlign } : {}),
    ...(segment.tateChuYoko ? { tateChuYoko: true } : {}),
    ...(segment.tateChuYokoCompress ? { tateChuYokoCompress: true } : {}),
    ...(rubyCellOf(segment) ? { rubyBasePiece: true as const } : {}),
    ...(segment.ruby && rubyCell && rubyPaintOps ? { ruby: {
      text: segment.ruby.text,
      advancePt: rubyCell.guidePx / rubyScale,
      authored: {
        ...(typography?.ruby?.align.status === 'valid' && typography.ruby.align.value
          ? { align: typography.ruby.align.value } : {}),
        ...(typography?.ruby?.baseFontSizePt.status === 'valid'
          && typography.ruby.baseFontSizePt.value !== null
          ? { baseFontSizePt: typography.ruby.baseFontSizePt.value } : {}),
        ...(rubyRaisePt === undefined ? {} : { raisePt: rubyRaisePt }),
        ...(typography?.ruby?.language.status === 'valid' && typography.ruby.language.value
          ? { language: typography.ruby.language.value } : {}),
      },
      paintOps: rubyPaintOps,
    } } : {}),
    ...(segment.emphasisMark ? { emphasisMark: segment.emphasisMark } : {}),
    ...(segment.effects ? (() => {
      const textEffects = wordRunTextEffects(segment.effects, calcEffectiveFontPx(segment, 1));
      return textEffects ? { textEffects } : {};
    })() : {}),
    ...(segment.highlight ? {
      highlight: retainedHighlightColor(segment.highlight),
    } : {}),
    ...(segment.background ? { background: `#${segment.background}` } : {}),
    ...(segment.border ? { runBorder: {
      val: typography?.border?.val.value ?? segment.border.style,
      color: segment.border.color ? `#${segment.border.color}` : '#000000',
      widthPt: segment.border.width,
      spacePt: segment.border.space ?? 0,
      ...(typography?.border?.themeColor.value
        ? { themeColor: typography.border.themeColor.value } : {}),
      ...(typography?.border?.themeTint.value
        ? { themeTint: typography.border.themeTint.value } : {}),
      ...(typography?.border?.themeShade.value
        ? { themeShade: typography.border.themeShade.value } : {}),
      ...(typography?.border?.shadow.status === 'valid'
        && typography.border.shadow.value !== null
        ? { shadow: typography.border.shadow.value } : {}),
      ...(typography?.border?.frame.status === 'valid'
        && typography.border.frame.value !== null
        ? { frame: typography.border.frame.value } : {}),
    } } : {}),
    ...(segment.revision ? { revision: segment.revision } : {}),
    typography: {
      caps: typography?.caps ?? false,
      smallCaps: typography?.smallCaps ?? segment.smallCaps === true,
      strike: typography?.strike ?? segment.strikethrough,
      doubleStrike: typography?.doubleStrike ?? segment.doubleStrikethrough === true,
      verticalAlign: typography?.verticalAlign ?? {
        status: segment.vertAlign ? 'valid' : 'missing',
        raw: segment.vertAlign ?? null,
        value: segment.vertAlign ?? null,
      },
      positionPt: typography?.positionPt ?? {
        status: segment.position === undefined ? 'missing' : 'valid',
        raw: segment.position === undefined ? null : String(segment.position * 2),
        value: segment.position ?? null,
      },
      emphasis: typography?.emphasis ?? {
        status: segment.emphasisMark ? 'valid' : 'missing',
        raw: segment.emphasisMark ?? null,
        value: segment.emphasisMark ?? null,
      },
      ...(typography?.underline ? { underline: typography.underline } : {}),
    },
    decorations: [],
    paintOps: [{
      text: segment.text,
      range: { start: sourceOffset, end: sourceEnd },
      offset: { xPt: 0, yPt: baselineOffsetPt },
      letterSpacingPt: effectiveCharacterSpacingPt(segment),
      scaleX: segment.charScale ?? 1,
      direction: segment.rtl ? 'rtl' : 'ltr',
      kerning: (segment.textShapeRequest?.kerning ?? wordKerningApplies(segment.fontSize, segment.kerning))
        || wordArabicTextKerned(segment.text) ? 'normal' : 'none',
      writingMode: segment.verticalRun ? 'vertical-rl' : 'horizontal-tb',
    }],
    ...(segment.hyperlink ? { hyperlink: segment.hyperlink } : {}),
  };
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

interface RetainedNumberingPlan {
  readonly bodyOffsetPt: number;
  readonly markerText: string;
  readonly markerWidthPt: number;
  readonly markerShiftPt: number;
  readonly shape: NonNullable<ReturnType<typeof shapeNumberingMarkerText>>['shape'] | null;
  readonly lineBox?: import('./numbering-marker.js').NumberingMarkerLineBox;
  readonly verticalCells?: import('./numbering-marker.js').NumberingMarkerGeometry['verticalCells'];
}

function retainedNumberingPlan(
  paragraph: ParagraphAcquisitionInput,
  context: ParagraphLayoutContext,
  options: Pick<ParagraphAcquisitionOptions, 'environment'>,
): RetainedNumberingPlan | undefined {
  const numbering = paragraph.numbering;
  if (!numbering) return undefined;
  if (context.numberingMarkerGeometry) return context.numberingMarkerGeometry;
  const markerInput = paragraph.numberingMarkerShapeInput;
  const service = options.environment.layoutServices?.text;
  if (!markerInput || !service) return undefined;
  return resolveNumberingMarkerGeometry(numbering, markerInput, {
    // Marker alignment is authored at the hanging-indent reference. The
    // context's firstIndentPt is already the resolved BODY offset.
    authoredFirstIndentPt: paragraph.indentFirst,
    leadingIndentPt: context.baseRtl ? context.physicalIndentRightPt : context.physicalIndentLeftPt,
    tabStops: paragraph.tabStops,
    defaultTabPt: context.defaultTabPt,
    ...(options.environment.compat ? { compat: options.environment.compat } : {}),
    verticalGlyphs: verticalGlyphFlow(options.environment) ? options.environment.verticalGlyphMeasurement : undefined,
  }, service);
}

/** An ordinary top-level paragraph of the main body, whatever environment its
 * caller carries. */
function ordinaryBodyRoot(options: Pick<ParagraphAcquisitionOptions,
  'source' | 'ordinaryFlow' | 'anchorCellBounds'>): boolean {
  return options.source.story === 'body' && options.source.storyInstance === 'body'
    && options.source.path.length === 1 && options.ordinaryFlow && options.anchorCellBounds === undefined;
}

/** WORD_AUTO_MULTIPLE_LINE_PAGE_FIT's measured story: an ordinary top-level
 * main-body paragraph, not framed, anchored in a cell or a text-frame group
 * member. The section's columns and page bottom are the paginator's. */
function wordAutoMultipleOverhangScope(
  paragraph: Pick<ParagraphAcquisitionInput, 'framePr'>,
  options: Pick<ParagraphAcquisitionOptions,
    'source' | 'ordinaryFlow' | 'anchorCellBounds' | 'frameGroupMember'>,
): boolean {
  return ordinaryBodyRoot(options) && !paragraph.framePr && options.frameGroupMember !== true;
}

/** The measured frame belongs to ordinary root body paragraphs, never a
 * frame, story, table cell, compatibility shape or active document grid.
 * Keep this semantic admission identical in the reusable line-cache key. */
function numberedWindowScopeEligible(options: Pick<ParagraphAcquisitionOptions,
  'source' | 'ordinaryFlow' | 'anchorCellBounds' | 'context'>): boolean {
  return options.source.story === 'body' && options.source.storyInstance === 'body'
    && options.source.path.length === 1 && options.ordinaryFlow
    && options.anchorCellBounds === undefined && !options.context.runDirectionUnauthored
    && !options.context.lineGrid.active && !options.context.characterGrid.active;
}

/** Body start for a numbered first line whose marker leading edge a float
 * moved (WrapLayoutCtx.numberingFirstLine; issue #1883). */
function numberingFirstLineWindow(
  paragraph: ParagraphAcquisitionInput,
  context: ParagraphLayoutContext,
  options: Pick<ParagraphAcquisitionOptions, 'environment' | 'source' | 'ordinaryFlow' | 'anchorCellBounds' | 'context'>,
  ownsUnresolvedFloatFrame: boolean,
): NonNullable<import('../line-breaker/model.js').WrapLayoutCtx['numberingFirstLine']> | undefined {
  const numbering = paragraph.numbering;
  const markerInput = paragraph.numberingMarkerShapeInput;
  const service = options.environment.layoutServices?.text;
  // Same admission as applyNumberingBodyOffset (numbering-marker.ts).
  if (!numbering || !markerInput || !service
    || (numbering.text === '' && numbering.picBulletImagePath == null)) return undefined;
  // `word-numbered-window-frame` (modes absent/12/14): marker,
  // custom stops and automatic grid follow each actual column float window;
  // the implicit hanging stop remains at max(indent, window). This is NOT
  // Part4 §14.8.3.12's true-flag full-relative-indent rule. Preserve true,
  // modern, RTL, non-left markers/suffixes and unsupported geometry unchanged.
  // Part4 §14.8.3.16/.31 can remove the implicit stop; either true setting
  // therefore also stays outside this observed frame, not normalized to false.
  // Querying only the indented band loses an exclusion before/equal to its
  // first edge; one column-owned frame must drive admission AND retained paint.
  // Controls distinguish implicit/custom/grid stops, equality and pre-start
  // floats, narrow multi-gap heads and tight windows. Empty items, positive
  // first indents, non-left stops and out-of-column authored starts are outside
  // this observed class. Widths/heads/grid intervals stay source-measured.
  // Only self-owned, initially unresolved floats were measured. External/mixed
  // exclusions and pre-resolved wrap contexts retain the established frame.
  // East Asian hanging composition is unmeasured by this legacy Latin class.
  const numberedWindowFrameApplies = ownsUnresolvedFloatFrame && !context.hasEastAsianText && numberedWindowScopeEligible(options) && !context.baseRtl && !options.environment.verticalCJK
    && !options.environment.verticalPageFrame
    && compatOf(options.environment).numberedWindowFrame
    && (paragraph.alignment == null || paragraph.alignment === 'left' || paragraph.alignment === 'start')
    && (numbering.jc == null || numbering.jc === 'left') && (numbering.suff || 'tab') === 'tab'
    && !numbering.picBulletImagePath && paragraph.indentFirst <= 0
    && context.physicalIndentLeftPt + paragraph.indentFirst >= 0
    && paragraph.tabStops.every(stop => stop.alignment === 'left')
    && paragraph.runs.some(run => run.type === 'text' && run.text.trim().length > 0);
  return {
    authoredFirstIndentPx: paragraph.indentFirst,
    ...(numberedWindowFrameApplies ? { columnOriginInsetPx: context.physicalIndentLeftPt } : {}),
    bodyIndentAt: (markerLeadingEdgePx) => resolveNumberingMarkerGeometry(numbering, markerInput, {
      authoredFirstIndentPt: markerLeadingEdgePx,
      ...(numberedWindowFrameApplies ? { suffixFrameOriginPt: markerLeadingEdgePx - paragraph.indentFirst } : {}),
      // Tab stops are measured from the leading margin: the right one in RTL.
      leadingIndentPt: context.baseRtl ? context.physicalIndentRightPt : context.physicalIndentLeftPt,
      tabStops: paragraph.tabStops,
      defaultTabPt: context.defaultTabPt,
      ...(options.environment.compat ? { compat: options.environment.compat } : {}),
      verticalGlyphs: verticalGlyphFlow(options.environment) ? options.environment.verticalGlyphMeasurement : undefined,
    }, service).bodyOffsetPt,
  };
}

function numberingAlignedLeadingEdgePt(
  plan: RetainedNumberingPlan,
  context: ParagraphLayoutContext,
  paragraphXPt: number,
  availableWidthPt: number,
  line: LineLayout,
  lineStartCompressionPt: number,
  moved?: Readonly<{ leadingEdgePx: number; authoredFirstIndentPt: number }>,
): number {
  // A float moved the marker's leading edge (numberingFirstLineWindow): the
  // aligned edge is chosen so that numberingMarkerPhysicalLeft puts the
  // marker's logical start at that edge.
  if (moved) {
    const offsetPt = moved.leadingEdgePx - moved.authoredFirstIndentPt;
    return context.baseRtl ? paragraphXPt + availableWidthPt - offsetPt : paragraphXPt + offsetPt;
  }
  // Non-empty lines retain their aligned body bounds. A numbering-only line has
  // zero width and therefore retains the paragraph frame origin instead of a
  // body origin with the resolved marker suffix offset applied.
  if (line.bounds.widthPt <= 0) {
    return context.baseRtl ? paragraphXPt + availableWidthPt : paragraphXPt;
  }
  // WORD_TOP_LINE_PUNCTUATION_COMPRESSION moves the text, not its label.
  return context.baseRtl
    ? line.bounds.xPt + line.bounds.widthPt + plan.bodyOffsetPt
    : line.bounds.xPt + lineStartCompressionPt - plan.bodyOffsetPt;
}

/** WORD_NUMBERING_MARKER_POSITION: how far the marker stands above the
 * baseline of its line. An upright vertical line keeps it on the axis. */
function numberingMarkerPositionPt(
  paragraph: ParagraphAcquisitionInput,
  environment: Pick<ParagraphMeasurementEnvironment, 'verticalCJK' | 'verticalFrameLines'>,
): number {
  void WORD_NUMBERING_MARKER_POSITION;
  return environment.verticalCJK === true || environment.verticalFrameLines !== undefined
    ? 0 : paragraph.numberingMarkerShapeInput?.positionPt ?? 0;
}

function numberingMarkerPlacements(
  plan: RetainedNumberingPlan,
  paragraph: ParagraphAcquisitionInput,
  context: ParagraphLayoutContext,
  paragraphXPt: number,
  availableWidthPt: number,
  line: LineLayout,
  lineStartCompressionPt: number,
  movedLeadingEdgePx?: number,
  markup?: TrackChangeMarkup,
  baselinePt = line.baselinePt,
): readonly TextPlacement[] {
  if (!plan.shape || plan.markerText === '') return [];
  // A hidden label (level rPr w:vanish) keeps its placement and geometry for
  // every consumer (borders, shading, line boxes); paint and the text layer skip it.
  const hidden = paragraph.numberingMarkerShapeInput?.hidden === true;
  const shape = plan.shape;
  const markerLeftPt = numberingMarkerPhysicalLeft({
    baseRtl: context.baseRtl,
    alignedLeadingEdgePt: numberingAlignedLeadingEdgePt(
      plan,
      context,
      paragraphXPt,
      availableWidthPt,
      line,
      lineStartCompressionPt,
      movedLeadingEdgePx === undefined ? undefined
        : { leadingEdgePx: movedLeadingEdgePx, authoredFirstIndentPt: paragraph.indentFirst },
    ),
    authoredFirstIndentPt: paragraph.indentFirst,
    markerShiftPt: plan.markerShiftPt,
    markerWidthPt: plan.markerWidthPt,
  });
  const rangeBase = -plan.markerText.length;
  const color: TextPlacement['color'] = markup
    ? { kind: 'explicit', color: markup.color }
    : paragraph.numbering?.color
    ? { kind: 'explicit', color: `#${paragraph.numbering.color}` }
    : paragraph.numbering?.colorAuto
      ? { kind: 'auto' }
      : paragraph.paragraphMarkColor
        ? { kind: 'explicit', color: `#${paragraph.paragraphMarkColor}` }
        : { kind: 'default' };
  let spanOffsetPt = 0;
  return shape.spans.map((span, spanIndex) => {
    const offsetPt = spanOffsetPt;
    const fontSizePt = paragraph.numberingMarkerShapeInput?.fontSizePt ?? span.ascentPt + span.descentPt;
    const kerning = numberingMarkerKerning(paragraph.numberingMarkerShapeInput, span.text);
    // WORD_VERTICAL_LINE_CENTRED_BOX: the label of an upright vertical line
    // paints the cells its text would: East Asian characters stand upright in
    // their vertical forms, others are turned, all centred on the axis.
    const cells = plan.verticalCells?.[spanIndex];
    const advancePt = cells ? cells.reduce((sum, cell) => sum + cell.advancePt, 0) : span.advancePt;
    spanOffsetPt += advancePt;
    const shaped = shape.clusters
      ?.filter((cluster) => cluster.range.start >= span.start && cluster.range.end <= span.end)
      .map((cluster) => ({
        range: { start: rangeBase + cluster.range.start, end: rangeBase + cluster.range.end },
        offset: { xPt: cluster.offsetPt - offsetPt, yPt: 0 },
        advancePt: cluster.advancePt,
      }));
    let penPt = 0;
    const clusters = cells
      ? cells.flatMap((cell) => {
          const startPt = penPt;
          penPt += cell.advancePt;
          const range = {
            start: rangeBase + span.start + cell.range.start, end: rangeBase + span.start + cell.range.end,
          };
          // A turned cell keeps its shaped graphemes, from the cell's pen.
          const turned = cell.orientation === 'sideways'
            ? shaped?.filter((cluster) => cluster.range.start >= range.start && cluster.range.end <= range.end) ?? []
            : [];
          return turned.length > 0
            ? turned.map((cluster) => ({
                ...cluster, offset: { xPt: startPt + cluster.offset.xPt - turned[0]!.offset.xPt, yPt: 0 },
              }))
            : [{ range, offset: { xPt: startPt, yPt: 0 }, advancePt: cell.advancePt }];
        })
      : shaped ?? [{
          range: { start: rangeBase + span.start, end: rangeBase + span.end },
          offset: { xPt: 0, yPt: 0 }, advancePt: span.advancePt,
        }];
    const xPt = markerLeftPt + offsetPt;
    const fontBox = {
      xPt, yPt: baselinePt - span.ascentPt,
      widthPt: advancePt, heightPt: span.ascentPt + span.descentPt,
    };
    return {
      kind: 'text', role: 'numbering-marker', text: span.text,
      ...(hidden ? { hidden: true as const } : {}),
      range: { start: rangeBase + span.start, end: rangeBase + span.end },
      origin: { xPt, yPt: baselinePt },
      bounds: cells ? { ...fontBox, yPt: baselinePt - fontBox.heightPt / 2 } : fontBox,
      ...(cells ? { highlightBounds: fontBox } : {}),
      advancePt, clusters,
      paintOps: cells ? cells.map((cell) => ({
        text: cell.text,
        range: { start: rangeBase + span.start + cell.range.start, end: rangeBase + span.start + cell.range.end },
        offset: { xPt: cell.originPt, yPt: 0 }, letterSpacingPt: 0, scaleX: 1,
        direction: context.baseRtl ? 'rtl' as const : 'ltr' as const, kerning,
        writingMode: 'vertical-rl' as const,
        glyphOrientation: cell.orientation,
        ...(cell.verticalFeature ? { verticalFeature: true as const } : {}),
        glyphOffsetPt: cell.drawOffsetPt,
      })) : [{
        text: span.text,
        range: { start: rangeBase + span.start, end: rangeBase + span.end },
        offset: { xPt: 0, yPt: 0 }, letterSpacingPt: 0, scaleX: 1,
        direction: context.baseRtl ? 'rtl' : 'ltr', kerning,
        writingMode: 'horizontal-tb',
      }],
      color, fontRoute: span.fontRoute, fontSizePt,
      fontWeight: span.font.weight, fontStyle: span.font.style,
      direction: context.baseRtl ? 'rtl' : 'ltr', decorations: [],
    } satisfies TextPlacement;
  });
}

/** `word-track-change-decoration`: `line` with the number of an inserted
 * paragraph (`markers`, already in the revision colour) before its text, and
 * the insertion's underline from the number through its suffix. Where the
 * insertion's own underline starts at the text, that rule is extended, so one
 * rule runs under both whatever the face of the number. */
function lineWithInsertedNumber(
  line: LineLayout,
  markers: readonly TextPlacement[],
  markup: TrackChangeMarkup,
  plan: RetainedNumberingPlan,
  paragraph: ParagraphAcquisitionInput,
  options: Pick<ParagraphAcquisitionOptions, 'environment'>,
  baseRtl: boolean,
  overSide: boolean,
): LineLayout {
  const placements: LineLayout['placements'] = [...markers, ...line.placements];
  const first = markers[0]!;
  if (first.hidden) return { ...line, placements };
  const leftPt = first.bounds.xPt;
  const rightPt = leftPt + plan.markerWidthPt;
  const empty = line.bounds.widthPt <= 0;
  const suffixPt = plan.bodyOffsetPt - paragraph.indentFirst - plan.markerShiftPt - plan.markerWidthPt;
  const textEdgePt = baseRtl
    ? empty ? leftPt - suffixPt : line.bounds.xPt + line.bounds.widthPt
    : empty ? rightPt + suffixPt : line.bounds.xPt;
  const extended = placements.findIndex((placement) => (placement.kind === 'text' || placement.kind === 'tab')
    && placement.decorations?.some(continues));
  function continues(rule: TextDecorationLayout): boolean {
    return rule.kind === 'underline' && rule.style === 'solid' && rule.color === markup.color
      && sameCoordinateWithinFloatingPrecision(baseRtl ? rule.to.xPt : rule.from.xPt, textEdgePt);
  }
  if (extended >= 0) {
    return { ...line, placements: placements.map((placement, index) => index !== extended
      || (placement.kind !== 'text' && placement.kind !== 'tab') ? placement : {
        ...placement,
        decorations: placement.decorations!.map((rule) => !continues(rule) ? rule : baseRtl
          ? { ...rule, to: { ...rule.to, xPt: rightPt } }
          : { ...rule, from: { ...rule.from, xPt: leftPt } }),
      }) };
  }
  const input = paragraph.numberingMarkerShapeInput;
  const glyphProbe = (glyph: string) =>
    input && shapeNumberingMarkerText(input, glyph, 1, options.environment.layoutServices?.text)?.shape.spans[0];
  const measured = glyphProbe('_');
  const probe = measured && clampedRuleProbe('_', measured, () => glyphProbe('-') ?? measured, input!.fontSizePt);
  if (!probe || !plan.shape) return { ...line, placements };
  const fromPt = baseRtl ? Math.min(textEdgePt, leftPt) : leftPt;
  const rules = retainedTextDecorations({
    origin: { xPt: fromPt, yPt: first.origin.yPt },
    advancePt: (baseRtl ? rightPt : Math.max(textEdgePt, rightPt)) - fromPt,
    base: plan.shape,
    color: markup.color,
    underline: { color: markup.color, probe },
  });
  const decorations = overSide
    ? overSideUnderlines(rules, first.origin.yPt + (plan.shape.descentPt - plan.shape.ascentPt) / 2)! : rules;
  return { ...line, placements: [{ ...first, decorations }, ...placements.slice(1)] };
}

function retainedHexColor(value: string | null | undefined): string | undefined {
  if (!value) return undefined;
  return value.startsWith('#') ? value : `#${value}`;
}

function retainEffectiveTextBackground(
  lines: readonly LineLayout[],
  paragraphShading: string | null | undefined,
  containerShading: string | null | undefined,
): readonly LineLayout[] {
  // `word-auto-text-contrast-effective-background`
  const behind = retainedHexColor(paragraphShading) ?? retainedHexColor(containerShading);
  const contrast = (own: string | undefined): TextPlacement['color'] => own
    ? { kind: 'auto', background: own }
    : { kind: 'explicit', color: wordAutoTextOnShading(behind!) };
  return lines.map((line) => {
    let changed = false;
    const placements = line.placements.map((placement) => {
      if (placement.kind !== 'text') return placement;
      if (placement.paintSpans) {
        // Each stretch of the piece contrasts with what is behind it.
        if (!placement.paintSpans.some((span) => (span.background ?? behind) && span.color.kind !== 'explicit')) {
          return placement;
        }
        changed = true;
        return {
          ...placement,
          paintSpans: placement.paintSpans.map((span) => (span.background ?? behind) && span.color.kind !== 'explicit'
            ? { ...span, color: contrast(span.background) }
            : span),
        } satisfies TextPlacement;
      }
      // The highlight paints over the run shading, so it is the visible colour.
      const own = placement.highlight ?? placement.background;
      if (!(own ?? behind) || placement.color.kind === 'explicit') return placement;
      changed = true;
      return { ...placement, color: contrast(own) } satisfies TextPlacement;
    });
    // An unchanged line keeps its identity: planLine sealed it as a deeply
    // frozen root, which the paragraph freeze walk skips. A copy would make
    // that walk re-enter every placement of the line.
    return changed ? sealLineCopy({ ...line, placements }, [line]) : line;
  });
}

function visibleParagraphBorder(
  edge: NonNullable<ParagraphAcquisitionInput['borders']>['top'],
): edge is NonNullable<typeof edge> {
  return edge != null && edge.style !== 'none';
}

/** `word-paragraph-box-side-reach`: the fill of a line beside a float reaches
 * past both ends of each gap the line occupies. */
function withWrapFillReach(lines: readonly LineLayout[], reachPt: number): readonly LineLayout[] {
  if (!lines.some((line) => line.wrapBounds || line.wrapFragments)) return lines;
  const reach = (rect: LayoutRect): LayoutRect =>
    ({ ...rect, xPt: rect.xPt - reachPt, widthPt: rect.widthPt + 2 * reachPt });
  return lines.map((line) => line.wrapBounds || line.wrapFragments ? sealLineCopy({
    ...line,
    ...(line.wrapBounds ? { wrapBounds: reach(line.wrapBounds) } : {}),
    ...(line.wrapFragments ? { wrapFragments: line.wrapFragments.map(reach) } : {}),
  }, [line]) : line);
}

function paragraphDecorationBox(
  paragraph: ParagraphAcquisitionInput,
  lines: readonly LineLayout[],
  paragraphXPt: number,
  availableWidthPt: number,
  contentTopPt: number,
  contentHeightPt: number,
  topSpacePt: number,
  bottomSpacePt: number,
  sideReachPt: number,
): LayoutRect {
  let leftPt = paragraphXPt;
  let rightPt = paragraphXPt + availableWidthPt;
  const hangingOutset = paragraphBorderHangingOutsetPt(paragraph);
  leftPt -= hangingOutset.leftPt;
  rightPt += hangingOutset.rightPt;
  for (const placement of lines.flatMap((line) => line.placements)) {
    const marker = placement.kind === 'text' && placement.role === 'numbering-marker'
      || placement.kind === 'resource' && placement.resourceKind === 'picture-bullet';
    if (!marker || !placement.bounds) continue;
    leftPt = Math.min(leftPt, placement.bounds.xPt);
    rightPt = Math.max(rightPt, placement.bounds.xPt + placement.bounds.widthPt);
  }
  const borders = paragraph.borders;
  // `word-paragraph-shading-border-box`
  const leftSpacePt = visibleParagraphBorder(borders?.left ?? null) ? borders!.left!.space ?? 0 : 0;
  const rightSpacePt = visibleParagraphBorder(borders?.right ?? null) ? borders!.right!.space ?? 0 : 0;
  return {
    xPt: leftPt - leftSpacePt - sideReachPt,
    yPt: contentTopPt - topSpacePt,
    widthPt: rightPt - leftPt + leftSpacePt + rightSpacePt + 2 * sideReachPt,
    heightPt: contentHeightPt + topSpacePt + bottomSpacePt,
  };
}

function retainedColorString(color: TextPlacement['color']): string {
  if (color.kind === 'explicit') return color.color;
  if (color.kind === 'auto') return autoContrastColor(color.background ?? '#FFFFFF');
  return '#000000';
}

function completeInkBounds(
  shape: import('./text.js').TextShapeResult,
): import('./text.js').GlyphInkBounds {
  return shape.inkBounds ?? {
    xMinPt: 0,
    xMaxPt: shape.advancePt,
    ascentPt: shape.ascentPt,
    descentPt: shape.descentPt,
  };
}

/** The glyph painted for one §17.18.24 ST_Em mark (implementation-dependent
 * per §17.18.24). Font-source demand reads it so the glyph's subset loads. */
export function emphasisGlyph(mark: string): string {
  if (mark === 'circle') return '○';
  if (mark === 'comma') return '﹅';
  return '•';
}

function retainedGeometryPlan(
  segment: LayoutTextSeg,
  sourceOffset: number,
  color: TextPlacement['color'],
  /** The stretch of the segment's text whose ink an underline clears (a
   * paint span's own, as a run's own); absent, the whole text's. */
  ink?: Readonly<{ start: number; end: number }>,
): RetainedTextGeometryPlan | undefined {
  if (!(segment.highlight || segment.underline || segment.strikethrough
    || segment.doubleStrikethrough || segment.emphasisMark || segment.trackChangesMarkup)) return undefined;
  const rules = runRules(segment, segment.trackChangesMarkup, retainedColorString(color));
  const service = segment.textLayoutService;
  const request = segment.textShapeRequest;
  if (!service || !request) {
    throw new Error('Retained typography geometry requires TextLayoutService');
  }
  // Rules take the size raised or lowered text is painted at
  // (`word-strike-geometry`, `word-shifted-underline-geometry`).
  const fontSizePt = calcEffectiveFontPx({ fontSize: request.fontSizePt, vertAlign: segment.vertAlign }, 1);
  const glyphProbe = (text: string): RetainedInkMetric => {
    const measured = service.shape({ ...independentTextShapeRequest(request, text), fontSizePt, measure: true });
    const span = measured.spans[0];
    if (!span || measured.spans.length !== 1 || span.start !== 0 || span.end !== text.length) {
      throw new Error('Retained decoration probe requires one selected-face span');
    }
    return {
      ascentPt: span.ascentPt,
      descentPt: span.descentPt,
      ...(span.inkBounds ? { inkBounds: span.inkBounds } : {}),
    };
  };
  const ruleProbe = (glyph: '_' | '-') =>
    clampedRuleProbe(glyph, glyphProbe(glyph), () => glyphProbe('-'), fontSizePt);
  const fontBox = segment.selectedFaceFontBox;
  if (!fontBox || !segment.selectedFaceInkBounds) {
    throw new Error('Retained typography geometry requires authoritative selected-face metrics');
  }
  const base: RetainedInkMetric = {
    ascentPt: fontBox.ascentPt,
    descentPt: fontBox.descentPt,
    inkBounds: ink && segment.underline
      ? completeInkBounds(service.shape({ ...sliceTextShapeRequest(request, ink.start, ink.end), fontSizePt, measure: true }))
      : segment.selectedFaceInkBounds,
  };
  const underline = rules.underline ? {
    ...rules.underline,
    probe: ruleProbe('_'),
    ...(segment.vertAlign ? { vertAlign: segment.vertAlign } : {}),
  } : undefined;
  const strike = rules.strike ? { ...rules.strike, probe: ruleProbe('-') } : undefined;
  const emphasis = segment.emphasisMark ? (() => {
    const glyph = emphasisGlyph(segment.emphasisMark);
    // The mark is generated text that is painted: its route language is
    // proved for the mark itself (named families must draw it), not taken
    // from the base piece's retained decision.
    const markShape = service.shape({
      ...independentTextShapeRequest(request, glyph), canvasLanguagePin: undefined, measure: true,
    });
    const markSpan = markShape.spans[0];
    if (!markSpan) throw new Error('Emphasis shaping produced no selected-face span');
    // §17.3.2.12 positions w:em against each base cluster's ink. Its font
    // selection must retain the same run range as the body placement.
    const clusterInk = (segment.shapedClusters ?? []).map((cluster): RetainedEmphasisClusterInk => {
      const text = segment.text.slice(cluster.range.start, cluster.range.end);
      return {
        text,
        range: {
          start: sourceOffset + cluster.range.start,
          end: sourceOffset + cluster.range.end,
        },
        ink: completeInkBounds(service.shape({
          ...sliceTextShapeRequest(request, cluster.range.start, cluster.range.end), measure: true,
        })),
      };
    });
    return {
      authored: segment.emphasisMark,
      glyph,
      mark: {
        inkBounds: completeInkBounds(markShape),
        fontRoute: markSpan.fontRoute,
        fontSizePt: request.fontSizePt,
        fontWeight: markSpan.font.weight,
        fontStyle: markSpan.font.style,
        color,
      },
      clusterInk,
    };
  })() : undefined;
  return {
    base,
    ...(underline ? { underline } : {}),
    ...(strike ? { strike } : {}),
    ...(emphasis ? { emphasis } : {}),
  };
}

function textPlanSegment(
  segment: LayoutTextSeg,
  paragraph: ParagraphLayoutSource,
  sourceOffset: number,
  characterGrid: DocGridCtx | undefined,
  sourceRun?: import('./text.js').ParagraphLayoutRun & Readonly<{
    anchorOccurrenceId?: string;
  }>,
  verticalGlyphMeasurement?: VerticalGlyphMeasurementService,
  sourceRuns?: TextPlacement['sourceRuns'],
  rubyPieces?: readonly LayoutTextSeg[],
  /** The line may be painted in bidi order (a right-to-left base or
   * right-to-left text on it, segmentsHaveRtl). Read only for a balanced
   * segment whose spacing varies. */
  lineMayReorder = false,
  /** Whether and how the markup view shows revisions. */
  view: Parameters<typeof trackChangeMarkup>[1] = {},
): MeasuredTextPlanSegment | MeasuredAnchorHostPlanSegment {
  if (segment.metricOnly) {
    const sourceMetrics = selectedFaceSourceMetrics(segment);
    return {
      kind: 'anchor-host', measuredWidthPt: 0,
      ...(sourceRun?.type === 'text' && (sourceRun.noteRef?.kind === 'footnote' || sourceRun.noteRef?.kind === 'endnote')
        ? { noteReference: { kind: sourceRun.noteRef.kind, id: sourceRun.noteRef.id } } : {}),
      range: { start: sourceOffset, end: sourceOffset },
      ...(sourceMetrics ? { sourceMetrics } : {}),
      ...(sourceRun?.type === 'anchorHost' && sourceRun.anchorOccurrenceId
        ? { anchorOccurrenceId: sourceRun.anchorOccurrenceId }
        : {}),
    };
  }
  // FORMATTING_SEAM_NO_BREAK: `painted` is the segment in the paint of the
  // run that owns the start of its text. Geometry is read from `segment`.
  const stretches = paintStretches(segment, paragraph, sourceRuns, view);
  const painted: LayoutTextSeg = stretches ? { ...segment, ...runPaint(stretches[0]!.run, view) } : segment;
  const horizontalProjection = textPlacement(painted, paragraph, sourceOffset, 0, 0, 0, 0, rubyPieces,
    stretches?.[0]!.runIndex);
  if (horizontalProjection.kind !== 'text') throw new Error('Visible text segment projected as anchor host');
  const paintPlan = stretches && stretches.length > 1 ? stretches.map((stretch): PaintSpanPlan => {
    // (The emphasis mark is the segment's, planned once below.)
    const span: LayoutTextSeg = { ...segment, ...runPaint(stretch.run, view), emphasisMark: undefined };
    const color = retainedTextColor(span, retainedTypographyInput(stretch.run));
    const geometry = retainedGeometryPlan(span, sourceOffset, color,
      { start: stretch.start - sourceOffset, end: stretch.end - sourceOffset });
    const background = span.highlight ? retainedHighlightColor(span.highlight)
      : span.background ? `#${span.background}` : undefined;
    return {
      range: { start: stretch.start, end: stretch.end },
      sourceRunIndex: stretch.runIndex,
      color,
      ...(background ? { background } : {}),
      ...(span.highlight ? { highlight: true as const } : {}),
      ...(geometry?.underline || geometry?.strike ? { geometry } : {}),
    };
  }) : undefined;
  // A vertical run's ruby guide was planned with its cell
  // (WORD_VERTICAL_RUBY_UPRIGHT_GUIDE).
  const projected = sourceRuns ? { ...horizontalProjection, sourceRuns } : horizontalProjection;
  const pitchPt = segLetterSpacingPx(segment, characterGrid, 1);
  // fitText replaces run tracking with its existing per-scalar allocation.
  const gridPt = segment.fitTextPerGapPx ?? segmentCharacterGridDeltaPx(segment, characterGrid, 1);
  const trackingPt = segment.fitTextPerGapPx !== undefined ? 0 : charSpacingDeltaPx(segment, 1);
  const scaleX = segment.charScale ?? 1;
  const baselineOffsetPt = retainedBaselineOffsetPt(segment);
  const ownsNativePrefix = hasNativeVisiblePrefix(segment);
  if (hasNativeUnitReceipt(segment) && segment.textShapeRequest?.baseDirection === 'rtl'
    && segment.text.endsWith(' ') && !ownsNativePrefix) {
    throw new TypeError('Selected native RTL suffix lost its visible-prefix authority');
  }
  // (Spans plan their own highlight, underline and strike.)
  const retainedGeometry = retainedGeometryPlan(paintPlan ? {
    ...segment, highlight: null, underline: false, strikethrough: false, doubleStrikethrough: false,
    trackChangesMarkup: undefined,
  } : painted, sourceOffset, projected.color);
  // (Any underlined stretch makes the line one that keeps its underlines.)
  const terminalUnderline = stretches ? stretches.some((stretch) => stretch.run.underline) : segment.underline;
  const candidateClusters = segment.shapedClusters;
  const shapedClusters = candidateClusters?.length
    && candidateClusters[0]?.range.start === 0
    && candidateClusters.at(-1)?.range.end === segment.text.length
    && candidateClusters.every((cluster, index) => index === 0
      || candidateClusters[index - 1]?.range.end === cluster.range.start)
    && candidateClusters.every((cluster) =>
      cluster.range.start < cluster.range.end
      && Number.isFinite(cluster.offsetPt)
      && Number.isFinite(cluster.advancePt))
      ? candidateClusters
      : undefined;
  if (segment.text.length > 0 && !shapedClusters) {
    throw new Error(
      'Visible text acquisition requires complete authoritative grapheme clusters from TextLayoutService',
    );
  }
  let precedingScalars = 0;
  let precedingPitchBearing = 0;
  // The compressions (ascending by end) are read with a running cursor over
  // the clusters (ascending, contiguous), not filtered per cluster: every
  // cluster of a run may carry one (WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH).
  // The sums add the same entries in the same order as a filtered reduce.
  const compressions = segment.punctuationCompressions;
  let compressionCursor = 0;
  let compressionBeforePt = 0;
  let lastClusterStart = -1;
  let clusters: TextClusterLayout[] = (shapedClusters ?? []).map((cluster, index): TextClusterLayout => {
    const prefix = segment.text.slice(0, cluster.range.start);
    const text = segment.text.slice(cluster.range.start, cluster.range.end);
    const counts = countSpacingCharacters(segment.text, cluster.range.start, cluster.range.end);
    const clusterSpacingPt = countedSpacingAdvance(counts, gridPt, trackingPt, pitchPt);
    const prefixSpacingPt = countedSpacingAdvance(
      { scalars: precedingScalars, pitchBearing: precedingPitchBearing }, gridPt, trackingPt, pitchPt,
    );
    precedingScalars += counts.scalars;
    precedingPitchBearing += counts.pitchBearing;
    const trailingFitPad = index === (shapedClusters?.length ?? 0) - 1
      ? segment.fitTextTrailingPadPx ?? 0
      : 0;
    let precedingPunctuationCompression = 0;
    let clusterPunctuationCompression = 0;
    if (compressions) {
      if (cluster.range.start < lastClusterStart) {
        compressionCursor = 0;
        compressionBeforePt = 0;
      }
      lastClusterStart = cluster.range.start;
      while (compressionCursor < compressions.length
        && compressions[compressionCursor]!.end <= cluster.range.start) {
        compressionBeforePt += compressions[compressionCursor]!.adjustmentPt;
        compressionCursor += 1;
      }
      precedingPunctuationCompression = compressionBeforePt;
      for (let next = compressionCursor;
        next < compressions.length && compressions[next]!.end <= cluster.range.end; next += 1) {
        clusterPunctuationCompression += compressions[next]!.adjustmentPt;
      }
    }
    const precedingWidthBalanceAdjustment =
      widthBalanceSpaceAdjustmentForTextPt(segment, prefix, characterGrid) * scaleX;
    const clusterWidthBalanceAdjustment =
      widthBalanceSpaceAdjustmentForTextPt(segment, text, characterGrid, cluster.range.start) * scaleX;
    return {
      range: {
        start: sourceOffset + cluster.range.start,
        end: sourceOffset + cluster.range.end,
      },
      offset: {
        xPt:
          cluster.offsetPt * scaleX
          + (segment.leadingWordBoundaryPx ?? 0)
          + (segment.autoSpaceLeadingPx ?? 0)
          + rubyBaseOffsetPx(segment)
          + prefixSpacingPt
          + precedingWidthBalanceAdjustment
          + precedingPunctuationCompression,
        yPt: baselineOffsetPt,
      },
      // The glyph as paint draws it: its font advance, scaled, without the
      // spacing, justification or padding added between glyphs.
      glyphAdvancePt: cluster.advancePt * scaleX,
      advancePt:
        cluster.advancePt * scaleX
        + clusterSpacingPt
        + clusterWidthBalanceAdjustment
        + trailingFitPad
        + clusterPunctuationCompression,
    };
  });
  // WORD_CONDENSED_SPACING_ADVANCE_FLOOR, from the contextual-advance
  // authority line fitting measured (segAdvanceWidth): an over-condensed
  // grapheme advances zero and later graphemes follow the floored pen.
  // Vertical runs take the floor from their planned cells below.
  /** Natural (scaled, unspaced) advance of each floored cluster, by source start. */
  const flooredClusterNaturalPt = new Map<number, number>();
  if (!segment.verticalRun && condensedSpacingMayFloor(segment, characterGrid, 1)) {
    // Without a shaping service the retained clusters are the only authority.
    const units: CondensedAdvanceUnits = {
      kind: 'natural-clusters',
      clusters: segment.textLayoutService && segment.textShapeRequest
        ? contextualGraphemeAdvances(
            segment, 0, segment.text.length, calcEffectiveFontPx(segment, 1),
            () => {
              throw new Error('Condensed cluster acquisition requires TextLayoutService');
            },
            () => {},
          )
        : (shapedClusters ?? []).map((cluster) => ({
            text: segment.text.slice(cluster.range.start, cluster.range.end),
            advancePx: cluster.advancePt,
          })),
    };
    const advances = condensedUnitAdvancesPx(segment, characterGrid, 1, units);
    if (condensedUnitsFloor(units, advances)) {
      let penPt = clusters[0]?.offset.xPt ?? 0;
      let unitStart = sourceOffset;
      clusters = units.clusters.map((unit, index) => {
        const range = { start: unitStart, end: unitStart + unit.text.length };
        unitStart = range.end;
        const advancePt = advances[index]! > 0 ? advances[index]! : 0;
        if (advances[index]! < 0) flooredClusterNaturalPt.set(range.start, unit.advancePx * scaleX);
        const placed = {
          range, offset: { xPt: penPt, yPt: baselineOffsetPt }, advancePt, glyphAdvancePt: unit.advancePx * scaleX,
        };
        penPt += advancePt;
        return placed;
      });
    }
  }
  // Vertical runs paint planned glyph cells; with a floored cell, retained
  // clusters and measurement (CondensedAdvanceUnits 'vertical-cells') follow
  // those cells. A compression on a floored cell cannot pull later cells back.
  const verticalCells = segment.verticalRun && verticalGlyphMeasurement
    ? verticalGlyphMeasurement.planRun({
        turned: symbolTextTurns(segment.symbolFontText, segment.text),
        turnedCenterPt: symbolTextCenterPt(segment, projected.fontSizePt),
        text: segment.text,
        font: canvasFontString(
          projected.fontRoute,
          projected.fontSizePt,
          projected.fontWeight,
          projected.fontStyle,
        ),
        fontKerning: projected.paintOps[0]!.kerning,
        lang: projected.fontRoute.lang,
        fontSizePt: projected.fontSizePt,
        letterSpacingPt: pitchPt,
        characterGridDeltaPt: gridPt,
        charScale: scaleX,
        growTrRotateInk: true,
        writingMode: projected.paintOps[0]!.writingMode,
      })
    : undefined;
  // A floor-reachable vertical run is planned again with its per-character
  // adjustments inside the floor; that plan, whose advances and origins
  // already include them, replaces the ordinary one only when a cell floors.
  let flooredVerticalCells: typeof verticalCells;
  if (verticalCells && verticalGlyphMeasurement
    && condensedSpacingMayFloor(segment, characterGrid, 1)) {
    const planned = verticalGlyphMeasurement.planRun({
      turned: symbolTextTurns(segment.symbolFontText, segment.text),
      turnedCenterPt: symbolTextCenterPt(segment, projected.fontSizePt),
      text: segment.text,
      font: canvasFontString(
        projected.fontRoute,
        projected.fontSizePt,
        projected.fontWeight,
        projected.fontStyle,
      ),
      fontKerning: projected.paintOps[0]!.kerning,
      lang: projected.fontRoute.lang,
      fontSizePt: projected.fontSizePt,
      letterSpacingPt: pitchPt,
      characterGridDeltaPt: gridPt,
      charScale: scaleX,
      growTrRotateInk: true,
      writingMode: projected.paintOps[0]!.writingMode,
      characterAdjustmentPt: condensedCharacterAdjustments(segment, characterGrid, 1),
    });
    if (planned.some((cell) => cell.floored)) {
      flooredVerticalCells = planned;
      let penPt = clusters[0]?.offset.xPt ?? 0;
      clusters = planned.map((cell) => {
        const placed = {
          range: { start: sourceOffset + cell.range.start, end: sourceOffset + cell.range.end },
          offset: { xPt: penPt, yPt: baselineOffsetPt },
          advancePt: cell.advancePt,
        };
        penPt += cell.advancePt;
        return placed;
      });
    }
  }
  // An ordinary planned vertical run paints its cells at the planner's
  // advances (a `vert` form's cell, a rotated glyph's ink growth), which
  // differ from the horizontal shaping advances the clusters were built from.
  // Its clusters take the same advances, so caret and selection intervals
  // stay on the painted glyphs: each cell starts where its operation's pen
  // does (the planned advances before it and the punctuation compressions
  // ending before it) and an upright or rotated cell's clusters share its
  // advance. A sideways cell is one contextual operation whose graphemes
  // the line was fitted with: they keep their shaped places and their fitted
  // advances from the cell's start, with everything fitting gave them that
  // the plan does not carry (the width-balanced advance of an authored
  // space, contextual kerning), and the cells after it follow that fitted
  // extent. A snapToChars East Asian run is rebuilt from its grid cells
  // below instead, and a floored plan above already follows its cells.
  if (verticalCells && !flooredVerticalCells && clusters.length > 0
    && !(segment.snapGridClass === 'eastAsia' && segment.snapGridCellPitchPx)) {
    const owners = plannedCellOwners(verticalCells, clusters.map((cluster) => ({
      start: cluster.range.start - sourceOffset,
      end: cluster.range.end - sourceOffset,
    })));
    // Every cluster lies in one cell, or the shaped geometry is kept whole.
    if (owners.every((owner) => owner >= 0)) {
      const leadPt = clusters[0]!.offset.xPt;
      const compressions = segment.punctuationCompressions;
      let compressionIndex = 0;
      let compressedPt = 0;
      let cellStartPt = 0;
      let cellIndex = 0;
      // Fitted extent of the sideways cells so far beyond their planned one.
      let fittedExcessPt = 0;
      const placed: TextClusterLayout[] = [];
      for (let first = 0; first < clusters.length;) {
        const owner = owners[first]!;
        let end = first + 1;
        while (end < clusters.length && owners[end] === owner) end += 1;
        for (; cellIndex < owner; cellIndex += 1) cellStartPt += verticalCells[cellIndex]!.advancePt;
        const cell = verticalCells[owner]!;
        // Compressions are ordered by their end, as the cells are.
        while (compressions && compressionIndex < compressions.length
          && compressions[compressionIndex]!.end <= cell.range.start) {
          compressedPt += compressions[compressionIndex]!.adjustmentPt;
          compressionIndex += 1;
        }
        let withinPt = 0;
        for (let probe = compressionIndex; compressions && probe < compressions.length
          && compressions[probe]!.end <= cell.range.end; probe += 1) {
          withinPt += compressions[probe]!.adjustmentPt;
        }
        const startPt = leadPt + cellStartPt + compressedPt + fittedExcessPt;
        const advancePt = Math.max(0, cell.advancePt + withinPt)
          + (end === clusters.length ? segment.fitTextTrailingPadPx ?? 0 : 0);
        const shapedStartPt = clusters[first]!.offset.xPt;
        for (let index = first; index < end; index += 1) {
          const cluster = clusters[index]!;
          let offsetPt: number;
          let ownPt: number;
          if (cell.orientation === 'sideways') {
            offsetPt = startPt + (cluster.offset.xPt - shapedStartPt);
            ownPt = cluster.advancePt;
          } else {
            ownPt = advancePt / (end - first);
            offsetPt = startPt + (index - first) * ownPt;
          }
          // Where the plan and the shaping agree (most text), the shaped
          // cluster is kept as it is, to the last bit.
          placed.push(Math.abs(offsetPt - cluster.offset.xPt) <= 1e-9 && Math.abs(ownPt - cluster.advancePt) <= 1e-9
            ? cluster
            : { ...cluster, offset: { xPt: offsetPt, yPt: cluster.offset.yPt }, advancePt: ownPt });
        }
        if (cell.orientation === 'sideways' && end < clusters.length) {
          const last = clusters[end - 1]!;
          fittedExcessPt += last.offset.xPt + last.advancePt - shapedStartPt - advancePt;
        }
        first = end;
      }
      clusters = placed;
    }
  }
  if (segment.latinSpaceCompressionPx && segment.text.endsWith(' ') && clusters.length > 0) {
    // The fit projections remove only the segment's trailing invisible U+0020
    // advances, shrinking each by the same share: one space under
    // WORD_LATIN_INTERWORD_XAVG_FLOOR, possibly several consecutive ones under
    // WORD_COMPRESSED_SPACE_LINE_FIT. Take each share from the cluster owning
    // that space and move later clusters with it, so retained clusters and
    // source-owned fragments stay inside the same shortened segment box;
    // Canvas paint operations still draw the preceding visible glyph naturally.
    const spacesStart = sourceOffset + segment.text.replace(/ +$/u, '').length;
    const perSpacePt = segment.latinSpaceCompressionPx
      / (sourceOffset + segment.text.length - spacesStart);
    let removedPt = 0;
    clusters = clusters.map((cluster) => {
      const spaces = Math.max(0, cluster.range.end - Math.max(cluster.range.start, spacesStart));
      if (spaces === 0 && removedPt === 0) return cluster;
      const placed = {
        ...cluster,
        offset: { ...cluster.offset, xPt: cluster.offset.xPt - removedPt },
        advancePt: Math.max(0, cluster.advancePt - spaces * perSpacePt),
      };
      removedPt += spaces * perSpacePt;
      return placed;
    });
  }
  const snapLeadingPadPt = segment.snapGridLeadingPadPx ?? 0;
  let decorationTerminalAdvancePt = segment.measuredWidth
    - (segment.snapGridTrailingPadPx ?? 0);
  let griddedTerminalInkAdvancePt: number | undefined;
  // The snapped clusters are rebuilt from whole cells; like the unsnapped
  // ones they keep the segment's lead (the seam pair, the automatic East
  // Asian gap and the ruby base offset inside its cell), which every
  // projection of the clusters (an upright cell's paint, hit-testing) reads.
  //
  // A horizontal cluster stays a pen: its offset is where its glyph is drawn
  // from, centred in its cells, and its paint operation takes that offset. A
  // planned vertical cluster (verticalRun) is the cells themselves: its
  // offset is the fitted cell start and its advance the cells, so the cells
  // of one line tile and never overlap however their glyph advances differ,
  // and the pen it centres is kept apart (glyphOffsetPt). Its operation is
  // derived once from that cell below: an upright or rotated glyph is drawn
  // centred on its origin, so it takes the cell midpoint and the planner's
  // own offset from its planned cell centre.
  const snappedCells = segment.verticalRun === true;
  /** By source start: how far inside its cells a horizontal cluster's pen
   * stands (PaintSpanPlan.leadPt). */
  const cellLeadPt = new Map<number, number>();
  if (segment.snapGridClass === 'eastAsia' && segment.snapGridCellPitchPx) {
    const cellPitchPt = segment.snapGridCellPitchPx;
    const leadPt = (segment.leadingWordBoundaryPx ?? 0) + (segment.autoSpaceLeadingPx ?? 0)
      + rubyBaseOffsetPx(segment);
    let precedingCells = 0;
    // The fitter's per-cluster allocation (it counts a vertical glyph's ink
    // growth), walked with one forward cursor over the ordered ranges.
    const fittedCells = segment.snapGridClusterCells;
    let fittedIndex = 0;
    clusters = clusters.map((cluster, index) => {
      const relativeStart = cluster.range.start - sourceOffset;
      while (fittedCells && fittedIndex < fittedCells.length
        && fittedCells[fittedIndex]!.start < relativeStart) fittedIndex++;
      const fitted = fittedCells?.[fittedIndex];
      const cells = fitted && fitted.start === relativeStart
        && fitted.end === cluster.range.end - sourceOffset
        ? fitted.cells
        : wordSnapToCharsEastAsianCellCount(cluster.advancePt, cellPitchPt);
      const allocatedAdvancePt = cells * cellPitchPt;
      const cellStartPt = leadPt + precedingCells * cellPitchPt;
      const centringPt = (allocatedAdvancePt - cluster.advancePt) / 2;
      const centeredOffsetPt = cellStartPt + centringPt;
      if (index === clusters.length - 1) {
        decorationTerminalAdvancePt = centeredOffsetPt + cluster.advancePt;
        const naturalClusterOffsetPt = shapedClusters?.[index]?.offsetPt;
        if (
          segment.selectedFaceInkBounds
          && naturalClusterOffsetPt !== undefined
          && !/\s$/u.test(segment.text)
        ) {
          // The selected-face ink bounds describe the whole unsnapped segment.
          // Translate the terminal glyph's tight extent from its natural
          // cluster origin to the independently centered final grid cell.
          griddedTerminalInkAdvancePt = centeredOffsetPt + Math.max(
            0,
            (segment.selectedFaceInkBounds.xMaxPt - naturalClusterOffsetPt) * scaleX,
          );
        }
      }
      const placed = {
        ...cluster,
        offset: {
          xPt: snappedCells ? cellStartPt : centeredOffsetPt,
          yPt: cluster.offset.yPt,
        },
        advancePt: allocatedAdvancePt,
        ...(snappedCells && centringPt !== 0 ? { glyphOffsetPt: centringPt } : {}),
      };
      if (!snappedCells && centringPt !== 0) cellLeadPt.set(cluster.range.start, centringPt);
      precedingCells += cells;
      return placed;
    });
  } else if (snapLeadingPadPt !== 0) {
    clusters = clusters.map((cluster) => ({
      ...cluster,
      offset: {
        xPt: cluster.offset.xPt + snapLeadingPadPt,
        yPt: cluster.offset.yPt,
      },
    }));
  }
  const {
    origin: _origin, bounds: _bounds, advancePt: _advancePt,
    paintOps, clusters: _clusters, ...style
  } = projected;
  const tateChuYokoScaleY = segment.tateChuYoko && segment.tateChuYokoCompress
    ? (() => {
        if (!segment.textLayoutService || !segment.textShapeRequest) {
          throw new Error('Tate-chu-yoko compression requires TextLayoutService');
        }
        const shape = segment.textLayoutService.shape({
          ...segment.textShapeRequest,
          fontSizePt: projected.fontSizePt,
          measure: true,
          clusterGeometry: false,
        });
        const fontBoxHeightPt = shape.ascentPt + shape.descentPt;
        return fontBoxHeightPt > projected.fontSizePt && fontBoxHeightPt > 0
          ? projected.fontSizePt / fontBoxHeightPt
          : 1;
      })()
    : 1;
  const hasInternalPunctuationCompression = segment.punctuationCompressions
    ?.some((compression) => compression.end < segment.text.length) ?? false;
  // A floored cluster cannot share Canvas letterSpacing with its neighbours:
  // its pen must stop at the floor, so it paints from its own retained origin.
  // A cursive cluster stays in its contextual operation, whose joined forms
  // trackedCursivePieces places at the tracked pens (withJoinedPieces).
  const splitFlooredStarts = new Set<number>();
  if (flooredClusterNaturalPt.size > 0) {
    for (const cluster of clusters) {
      if (flooredClusterNaturalPt.has(cluster.range.start) && !hasCursiveJoining(
        segment.text.slice(cluster.range.start - sourceOffset, cluster.range.end - sourceOffset),
      )) splitFlooredStarts.add(cluster.range.start);
    }
  }
  const hasFlooredClusters = splitFlooredStarts.size > 0;
  // WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH (balancedPaintSpacing): a
  // segment the rule did not adjust takes main's paint unchanged; one of
  // uniform spacing paints as a uniformly spaced segment (no cluster-origin
  // operations, letterSpacing pitch plus that spacing); only one whose
  // spacing varies (or that has floored clusters) is grouped below.
  const balancedPaint = segment.balancedRunSpacingAdjusted === true && !segment.verticalRun && !segment.tateChuYoko
    ? hasFlooredClusters ? 'varying' as const
      : balancedPaintSpacing(segment, clusters.map((cluster) => cluster.range.end - sourceOffset))
    : undefined;
  const balancedVarying = balancedPaint === 'varying';
  const balancedUniformPt = typeof balancedPaint === 'object' ? balancedPaint.uniformPt : 0;
  // A varying segment on a line that may reorder is split where its own
  // levels change in the direction it paints and placed in bidi order at
  // paint (flooredVisualPaintOperations), as floored operations are.
  const balancedSplitAtLevels = balancedVarying && lineMayReorder;
  const clusterOriginPaintOps = !segment.verticalRun && !segment.tateChuYoko
    && (balancedVarying
      || (typeof balancedPaint !== 'object' && (hasInternalPunctuationCompression || hasFlooredClusters)));
  const unpaddedPaintOps = segment.verticalRun
    ? (() => {
        if (!verticalGlyphMeasurement) {
          throw new Error('Vertical glyph planning capability is required for vertical text');
        }
        const template = paintOps[0]!;
        return (flooredVerticalCells ?? verticalCells ?? []).map((cell) => ({
          ...template,
          text: cell.text,
          range: {
            start: sourceOffset + cell.range.start,
            end: sourceOffset + cell.range.end,
          },
          offset: {
            xPt: cell.originPt + (flooredVerticalCells ? 0 : (
              segment.punctuationCompressions
                ?.filter((compression) => compression.end <= cell.range.start)
                .reduce((sum, compression) => sum + compression.adjustmentPt, 0)
              ?? 0
            )),
            yPt: baselineOffsetPt,
          },
          letterSpacingPt: pitchPt,
          glyphOrientation: cell.orientation,
          ...(cell.verticalFeature ? { verticalFeature: true } : {}),
          ...(cell.naturalAdvancePt !== undefined ? { naturalAdvancePt: cell.naturalAdvancePt } : {}),
          ...(cell.blockAxisInkBounds ? { blockAxisInkBounds: cell.blockAxisInkBounds } : {}),
          ...(cell.drawOffsetPt.xPt !== 0 || cell.drawOffsetPt.yPt !== 0
            ? { glyphOffsetPt: cell.drawOffsetPt }
            : {}),
        }));
      })()
    : segment.tateChuYoko
      ? paintOps.map((operation) => ({
          ...operation,
          offset: {
            // Centred on its own base: the ruby cell's widening is outside
            // it, and the base offset applies once below.
            xPt: operation.offset.xPt
              + (segment.measuredWidth - rubyPieceWideningPx(segment, rubyCellOf(segment)?.cell)) / 2,
            yPt: operation.offset.yPt,
          },
          glyphOrientation: 'upright' as const,
          ...(tateChuYokoScaleY !== 1 ? { scaleY: tateChuYokoScaleY } : {}),
        }))
      : clusterOriginPaintOps
        ? (() => {
            const template = paintOps[0]!;
            // Split operations are placed in bidi order at paint, so each
            // floored one stays level-uniform whichever direction the line
            // resolves. A varying balanced segment is split at its levels at
            // paint, in the direction it paints (splitAtLevelChanges).
            const levelChanges = hasFlooredClusters ? bidiLevelChanges(segment.text) : undefined;
            // A varying balanced segment (balancedPaintSpacing): its second
            // spacing is spacing, not compression. Clusters of equal
            // effective spacing paint as one contextual operation and the
            // paint splits only where the spacing changes; a group that
            // begins at such a change takes more clusters only if its first
            // cluster paints at its contextual advance alone. A compressed
            // cluster keeps main's check.
            const balancedSpacingPt = segment.balancedRunSpacingPt;
            const spacingOnly = (adjustment: number | null) => adjustment === null
              || (balancedSpacingPt !== undefined && adjustment === balancedSpacingPt)
              || adjustment === segment.balancedGridAdjustmentPt;
            const groups: Array<{
              start: number;
              end: number;
              offset: typeof clusters[number]['offset'];
              adjustmentPt: number | null;
              floored: boolean;
              /** The group's first cluster paints at its contextual advance
               * alone (judged when a cluster would join it). */
              neutral?: boolean;
            }> = [];
            // One fillText shapes a group's glyphs together, so a pair the
            // platform kerns (Chrome's text-spacing-trim kerns 。） for
            // example) moves the second glyph off the retained origin, which
            // the contextual prefix measurement already gave that kerning
            // (retainHorizontalPunctuationInkClearance). A compressed cluster
            // therefore joins its predecessor's group only when its
            // contextual advance equals its isolated one; otherwise it paints
            // from its own retained origin. Only consecutive compressed
            // clusters with equal adjustments are probed.
            // A segment is one span: one route and one substitute decision
            // (LayoutTextSeg.substituteScope). Without language stretches a
            // cluster's isolated shape then depends on its text alone, so it
            // is shaped once per distinct text (a run whose every cluster is
            // adjusted, WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH, repeats few).
            const isolatedByText = segment.textShapeRequest?.languageRanges === undefined
              && segment.textShapeRequest?.canvasLanguagePin?.parts === undefined
              ? new Map<string, number>() : undefined;
            const joinsShapingNeutrally = (start: number, end: number): boolean => {
              // Shaped clusters are contiguous and ascending: binary search.
              let low = 0;
              let high = shapedClusters?.length ?? 0;
              while (low < high) {
                const middle = (low + high) >>> 1;
                if (shapedClusters![middle]!.range.start < start) low = middle + 1;
                else high = middle;
              }
              const shaped = shapedClusters?.[low]?.range.start === start
                && shapedClusters[low]!.range.end === end ? shapedClusters[low] : undefined;
              const service = segment.textLayoutService;
              const request = segment.textShapeRequest;
              if (!shaped || !service || !request) return false;
              const clusterText = request.text.slice(shaped.range.start, shaped.range.end);
              let isolated = isolatedByText?.get(clusterText);
              if (isolated === undefined) {
                isolated = service.shape({
                  ...sliceTextShapeRequest(request, shaped.range.start, shaped.range.end),
                  measure: true,
                  clusterGeometry: false,
                }).advancePt;
                isolatedByText?.set(clusterText, isolated);
              }
              return Number.isFinite(isolated)
                && Math.abs(isolated - shaped.advancePt) <= 1e-6 * Math.max(1, Math.abs(isolated));
            };
            // One adjustment per cluster end, read with a running cursor
            // (both lists ascend) rather than a search per cluster.
            const compressionList = segment.punctuationCompressions ?? [];
            let compressionAt = 0;
            for (const cluster of clusters) {
              const relativeEnd = cluster.range.end - sourceOffset;
              if (compressionAt > 0 && compressionList[compressionAt - 1]!.end > relativeEnd) compressionAt = 0;
              while (compressionAt < compressionList.length && compressionList[compressionAt]!.end < relativeEnd) {
                compressionAt += 1;
              }
              const adjustmentPt = compressionList[compressionAt]?.end === relativeEnd
                ? compressionList[compressionAt]!.adjustmentPt : null;
              const floored = splitFlooredStarts.has(cluster.range.start);
              const previous = groups.at(-1);
              if (previous && !floored && !previous.floored
                && previous.adjustmentPt === adjustmentPt
                && !levelChanges?.(cluster.range.start - sourceOffset)
                && (balancedVarying
                  // A group that begins with a context-dependent cluster
                  // (the second of a kerned pair) would draw it at its
                  // isolated advance and move every cluster after it, so
                  // nothing joins such a group; the segment's first group
                  // starts where its contextual measurement starts.
                  ? (previous === groups[0] || (previous.neutral ??= joinsShapingNeutrally(
                    previous.start - sourceOffset, previous.end - sourceOffset,
                  ))) && (spacingOnly(adjustmentPt) || joinsShapingNeutrally(
                    cluster.range.start - sourceOffset, relativeEnd,
                  ))
                  : adjustmentPt === null || joinsShapingNeutrally(
                    cluster.range.start - sourceOffset, relativeEnd,
                  ))) {
                previous.end = cluster.range.end;
              } else {
                groups.push({
                  start: cluster.range.start,
                  end: cluster.range.end,
                  offset: cluster.offset,
                  adjustmentPt,
                  floored,
                });
              }
            }
            return groups.map((group) => {
              const text = segment.text.slice(group.start - sourceOffset, group.end - sourceOffset);
              return {
                ...template,
                text,
                range: { start: group.start, end: group.end },
                offset: group.offset,
                // A floored operation draws one cluster: no internal pitch,
                // and its glyph stays on its own origin in either direction.
                letterSpacingPt: group.floored ? 0 : pitchPt + (group.adjustmentPt ?? 0),
                ...(group.floored
                  ? { naturalAdvancePt: drawnGlyphAdvancePt(
                      segment, text, scaleX, flooredClusterNaturalPt.get(group.start)!,
                    ) }
                  : {}),
              };
            });
          })()
        : paintOps;
  const basePaintOps = segment.snapGridClass === 'eastAsia'
    ? (() => {
        const template = unpaddedPaintOps[0];
        if (!template) return unpaddedPaintOps;
        const plannedCells = segment.verticalRun ? flooredVerticalCells ?? verticalCells : undefined;
        if (plannedCells && plannedCells.length === unpaddedPaintOps.length) {
          // A planned vertical run keeps each cell's own glyph (its vertical
          // form, orientation, `vert` feature and draw offset) in its snapped
          // grid cell (the cluster: cell start and cells). An upright or
          // rotated glyph is drawn centred on its origin: the cell midpoint
          // and its offset from its planned cell centre, each applied once.
          // A sideways piece is drawn from its pen, centred in the cell, with
          // its offset from its planned cell's leading edge.
          let startPt = 0;
          const placed = plannedCells.map((cell, index) => {
            const startOfCell = startPt;
            startPt += cell.advancePt;
            return { cell, operation: unpaddedPaintOps[index]!, startPt: startOfCell };
          });
          const owners = plannedCellOwners(plannedCells, clusters.map((cluster) => ({
            start: cluster.range.start - sourceOffset,
            end: cluster.range.end - sourceOffset,
          })));
          return clusters.map((cluster, clusterIndex) => {
            const start = cluster.range.start - sourceOffset;
            const end = cluster.range.end - sourceOffset;
            const owner = owners[clusterIndex]! >= 0 ? placed[owners[clusterIndex]!] : undefined;
            const penPt = cluster.offset.xPt + (cluster.glyphOffsetPt ?? 0);
            if (!owner) {
              return {
                ...template,
                text: segment.text.slice(start, end),
                range: cluster.range,
                offset: { xPt: penPt, yPt: cluster.offset.yPt },
              };
            }
            const { cell, operation, startPt: cellStartPt } = owner;
            const whole = cell.range.start === start && cell.range.end === end;
            const xPt = cell.orientation === 'sideways'
              ? penPt + (whole ? cell.originPt - cellStartPt : 0)
              : cluster.offset.xPt + cluster.advancePt / 2
                + (cell.originPt - (cellStartPt + cell.advancePt / 2));
            return {
              ...operation,
              text: whole ? operation.text : segment.text.slice(start, end),
              range: cluster.range,
              offset: { xPt, yPt: operation.offset.yPt },
            };
          });
        }
        return clusters.map((cluster) => ({
          ...template,
          text: segment.text.slice(
            cluster.range.start - sourceOffset,
            cluster.range.end - sourceOffset,
          ),
          range: cluster.range,
          offset: cluster.glyphOffsetPt
            ? { xPt: cluster.offset.xPt + cluster.glyphOffsetPt, yPt: cluster.offset.yPt }
            : cluster.offset,
        }));
      })()
    : snapLeadingPadPt === 0
      ? unpaddedPaintOps
      : unpaddedPaintOps.map((operation) => ({
          ...operation,
          offset: {
            xPt: operation.offset.xPt + snapLeadingPadPt,
            yPt: operation.offset.yPt,
          },
        }));
  const retainedDecorationTerminalAdvancePt =
    characterGrid?.type === 'snapToChars'
    && terminalUnderline
    && !segment.verticalRun
    && paragraph.bidi !== true
    && segment.selectedFaceInkBounds
      ? griddedTerminalInkAdvancePt ?? (
          basePaintOps.length === 1
            ? basePaintOps[0]!.offset.xPt
              + (basePaintOps[0]!.glyphOffsetPt?.xPt ?? 0)
              + segment.selectedFaceInkBounds.xMaxPt * (basePaintOps[0]!.scaleX ?? 1)
            : decorationTerminalAdvancePt
        )
      : decorationTerminalAdvancePt;
  return {
    ...style,
    kind: 'text', measuredWidthPt: segment.measuredWidth,
    ...(hasNativeUnitReceipt(segment) ? { nativeBaseDirection: segment.nativeLevelUnit!.baseDirection } : {}),
    ...(ownsNativePrefix ? { nativeVisiblePrefix: segment.nativeVisiblePrefix } : {}),
    ...(segment.leadingWordBoundaryPx ? { leadingSeamPairPt: segment.leadingWordBoundaryPx } : {}),
    ...(clusterOriginPaintOps && balancedSplitAtLevels ? { levelUniformSplitPaint: true as const } : {}),
    characterGridDeltaPt: gridPt,
    ...(segment.latinSpaceCompressionPx ? {
      trailingSpaceCompressionPt: segment.latinSpaceCompressionPx,
    } : {}),
    // A discretionary glyph has real ink and advance, but no source UTF-16
    // units. Keep its shaped geometry at the authored zero-length boundary.
    clusters: segment.optionalHyphenGlyph ? clusters.map(cluster => ({
      ...cluster, range: { start: sourceOffset, end: sourceOffset },
    })) : clusters,
    basePaintOps: basePaintOps.map((operation) => ({
      ...operation,
      ...(segment.optionalHyphenGlyph ? { range: { start: sourceOffset, end: sourceOffset } } : {}),
      offset: { ...operation.offset,
        // Cluster-origin groups (punctuation compression, condensed floor)
        // and snapped East Asian cells take their origins from the clusters,
        // which already hold the word boundary, the automatic East Asian gap
        // and the ruby base offset.
        xPt: clusterOriginPaintOps || segment.snapGridClass === 'eastAsia'
          ? operation.offset.xPt
          : operation.offset.xPt + (segment.leadingWordBoundaryPx ?? 0)
            + (segment.autoSpaceLeadingPx ?? 0) + rubyBaseOffsetPx(segment) },
      // Measurement resolves w:spacing, docGrid character pitch, and w:fitText
      // into one authoritative per-scalar pitch. A planned vertical upright or
      // rotate cell already owns that pitch in its retained origin and advance;
      // applying Canvas letterSpacing again would move a centered single glyph
      // on the physical cross axis. Contextual sideways text and horizontal
      // tate-chu-yoko retain Canvas spacing within their multi-glyph operation.
      letterSpacingPt:
        segment.verticalRun && operation.glyphOrientation !== 'sideways'
          ? 0
          : clusterOriginPaintOps
            ? operation.letterSpacingPt
            : pitchPt + balancedUniformPt,
      ...(!segment.verticalRun && segment.selectedFaceInkBounds
        ? { inkBounds: segment.selectedFaceInkBounds }
        : {}),
      ...(!segment.verticalRun && segment.selectedFaceInkBounds
        && operation.glyphOrientation === undefined
        ? {
            blockAxisInkBounds: {
              startPt: (operation.glyphOffsetPt?.yPt ?? 0)
                - segment.selectedFaceInkBounds.ascentPt,
              endPt: (operation.glyphOffsetPt?.yPt ?? 0)
                + segment.selectedFaceInkBounds.descentPt,
            },
          }
        : {}),
    })),
    breakBefore: segment.breakBefore !== false,
    rtl: segment.rtl,
    digitsAsAN: segment.digitsAsAN,
    ...(segment.runIsolate ? { runIsolate: segment.runIsolate } : {}),
    ...(segment.bidiSpan ? { bidiSpan: segment.bidiSpan } : {}),
    fixedPitch: segment.fitTextRegionIndex !== undefined || segment.snapGridClass !== undefined
      || segment.tateChuYoko === true,
    ...(segment.listLabel !== undefined ? { listLabel: true as const } : {}),
    ...(characterGrid?.type === 'snapToChars' && terminalUnderline
      ? { decorationTerminalAdvancePt: retainedDecorationTerminalAdvancePt }
      : {}),
    ...(retainedGeometry ? { retainedGeometry } : {}),
    ...(paintPlan ? { paintPlan: characterGrid?.type === 'snapToChars' ? (() => {
      let first = 0;
      return paintPlan.map((span, index) => {
        // The stretch's first cluster, for the lead of its cells.
        while (first < clusters.length - 1 && clusters[first]!.range.start < span.range.start) first += 1;
        const leadPt = index > 0 ? cellLeadPt.get(clusters[first]!.range.start) : undefined;
        const led = leadPt ? { ...span, leadPt } : span;
        if (index === paintPlan.length - 1 || !stretches![index]!.run.underline
          || !segment.textLayoutService || !segment.textShapeRequest) return led;
        // The stretch's final cluster, shaped alone for its glyph's ink.
        let last = clusters.length - 1;
        while (last > 0 && clusters[last]!.range.start >= span.range.end) last -= 1;
        const cluster = clusters[last]!;
        const start = cluster.range.start - sourceOffset;
        const end = cluster.range.end - sourceOffset;
        const shape = segment.textLayoutService.shape({
          ...sliceTextShapeRequest(segment.textShapeRequest, start, end), measure: true,
        });
        const inked = !segment.verticalRun && paragraph.bidi !== true && !/\s$/u.test(segment.text.slice(start, end));
        return { ...led, terminalAdvancePt: cluster.offset.xPt + (cluster.glyphOffsetPt ?? 0)
          + (inked ? completeInkBounds(shape).xMaxPt : shape.advancePt) * scaleX };
      });
    })() : paintPlan } : {}),
    // (Half-cell spaces, WORD_BALANCED_SPACE_CELL, do not widen first.)
    ...(segment.widthBalanceSpaceSequence ? { widestSpacePt: 0 } : segment.latinSpaceFloorRatio !== undefined
      ? { widestSpacePt: wordEarlierJustifiedSpaceMaximumPt(
          calcEffectiveFontPx(segment, 1) * segment.latinSpaceFloorRatio * scaleX, trackingPt + gridPt) } : {}),
    ...(segment.autoSpaceBeforePt !== undefined && (segment.autoSpaceLeadingPx ?? 0) > 0
      ? { autoSpace: { appliedPt: segment.autoSpaceLeadingPx!, naturalPt: segment.autoSpaceBeforePt } }
      : {}),
    ...(segment.selectedFaceFontBox ? { selectedFaceFontBox: segment.selectedFaceFontBox } : {}),
    ...(segment.textLayoutService ? { textLayoutService: segment.textLayoutService } : {}),
    ...(segment.textShapeRequest ? { textShapeRequest: segment.textShapeRequest } : {}),
  };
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
function logicalOccurrenceMap(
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

function logicalTextSegmentLength(segment: LayoutTextSeg): number {
  return segment.metricOnly || segment.optionalHyphenGlyph ? 0 : segment.text.length;
}

function segmentOccurrenceLength(segment: LayoutTextSeg | LayoutTabSeg | LayoutImageSeg | LayoutMathSeg): number {
  if ('text' in segment) return logicalTextSegmentLength(segment);
  if ('math' in segment) return segment.fallbackText.length;
  return 1;
}

function planMeasuredLines(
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

function rebaseMeasuredLineRanges(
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

/** A mark-only paragraph still owns a real line box and baseline when numbering
 * paints there. Materializing that host through `planLine` keeps the marker on
 * the same retained geometry path as a marker followed by body text. */
function numberingMarkerHostLine(
  measured: MeasuredParagraph,
  paragraph: ParagraphAcquisitionInput,
  paragraphXPt: number,
  availableWidthPt: number,
  context: ParagraphLayoutContext,
): LineLayout {
  const advancePt = measured.contentEndYPt - measured.contentStartYPt;
  return planLine({
    paragraphXPt,
    availableWidthPt,
    alignment: paragraph.alignment,
    baseRtl: context.baseRtl,
    isFirstLine: true,
    isLastLine: true,
    stretchLastLine: context.stretchLastLine,
    line: {
      range: { start: 0, end: 0 },
      topPt: measured.contentStartYPt,
      baselinePt: measured.markPictureBaselineOffsetPt === undefined
        ? measured.contentEndYPt - measured.lastLineBelowBaselinePt
        : measured.contentStartYPt + measured.markPictureBaselineOffsetPt,
      advancePt,
      xOffsetPt: 0,
      availableWidthPt,
      endsWithBreak: false,
      segments: [],
    },
  });
}

type PublicAnchorPositionRun = Extract<
  ParagraphAcquisitionInput['runs'][number],
  { type: 'shape' | 'image' | 'chart' }
>;

function resolvedPublicAnchorLayoutRect(
  run: PublicAnchorPositionRun,
  options: ParagraphAcquisitionOptions,
): LayoutRect | null {
  const frames = options.anchorFrames;
  const horizontalReference = run.anchorXRelativeFrom
    ?? (run.anchorXFromMargin ? 'margin' : 'page');
  const verticalReference = run.anchorYRelativeFrom
    ?? (run.anchorYFromPara ? 'paragraph' : 'page');
  const page = frames?.page;
  const margin = frames?.margin;
  const leftMarginFrame = page && margin ? {
    xPt: page.xPt,
    yPt: page.yPt,
    widthPt: Math.max(0, margin.xPt - page.xPt),
    heightPt: page.heightPt,
  } : null;
  const rightMarginFrame = page && margin ? {
    xPt: margin.xPt + margin.widthPt,
    yPt: page.yPt,
    widthPt: Math.max(
      0,
      page.xPt + page.widthPt - margin.xPt - margin.widthPt,
    ),
    heightPt: page.heightPt,
  } : null;
  const topMarginFrame = page && margin ? {
    xPt: page.xPt,
    yPt: page.yPt,
    widthPt: page.widthPt,
    heightPt: Math.max(0, margin.yPt - page.yPt),
  } : null;
  const bottomMarginFrame = page && margin ? {
    xPt: page.xPt,
    yPt: margin.yPt + margin.heightPt,
    widthPt: page.widthPt,
    heightPt: Math.max(
      0,
      page.yPt + page.heightPt - margin.yPt - margin.heightPt,
    ),
  } : null;
  const evenPage = frames?.pageParity === 'even';
  const insideMarginFrame = evenPage ? rightMarginFrame : leftMarginFrame;
  const outsideMarginFrame = evenPage ? leftMarginFrame : rightMarginFrame;
  const horizontalFrame = horizontalReference === 'page' ? page
    : horizontalReference === 'column' || horizontalReference === 'character' ? frames?.column
      : horizontalReference === 'leftMargin' ? leftMarginFrame
        : horizontalReference === 'rightMargin' ? rightMarginFrame
          : horizontalReference === 'insideMargin' ? insideMarginFrame
            : horizontalReference === 'outsideMargin' ? outsideMarginFrame
              : margin;
  const verticalFrame = verticalReference === 'paragraph' ? {
    xPt: options.placement.paragraphXPt,
    yPt: options.placement.startYPt,
    widthPt: options.placement.availableWidthPt,
    heightPt: 0,
  } : verticalReference === 'line' || verticalReference === 'character' ? {
    xPt: options.placement.paragraphXPt,
    yPt: options.placement.startYPt,
    widthPt: options.placement.availableWidthPt,
    heightPt: 0,
  } : verticalReference === 'page' ? page
    : verticalReference === 'column' ? frames?.column
      : verticalReference === 'topMargin' ? topMarginFrame
        : verticalReference === 'bottomMargin' ? bottomMarginFrame
          : verticalReference === 'insideMargin'
            ? (evenPage ? bottomMarginFrame : topMarginFrame)
            : verticalReference === 'outsideMargin'
              ? (evenPage ? topMarginFrame : bottomMarginFrame)
              : margin;
  if (!horizontalFrame || !verticalFrame) return null;
  const widthPt = run.widthPt;
  const heightPt = run.heightPt;
  const offsetXPt = run.anchorXPt ?? 0;
  const offsetYPt = run.anchorYPt ?? 0;
  const pctPosH = run.type === 'shape' ? run.pctPosH : null;
  const pctPosV = run.type === 'shape' ? run.pctPosV : null;
  // pctPos and posOffset are an OOXML choice. Public hand-built values can
  // nevertheless carry both; preserve the established compatibility rule by
  // applying the explicit offset after the percentage.
  const xPt = pctPosH != null
    ? horizontalFrame.xPt + horizontalFrame.widthPt * pctPosH + offsetXPt
    : run.anchorXAlign === 'center'
      ? horizontalFrame.xPt + (horizontalFrame.widthPt - widthPt) / 2
      : run.anchorXAlign === 'right'
        || (run.anchorXAlign === 'outside' && !evenPage)
        || (run.anchorXAlign === 'inside' && evenPage)
        ? horizontalFrame.xPt + horizontalFrame.widthPt - widthPt
        : horizontalFrame.xPt + offsetXPt;
  const yPt = pctPosV != null
    ? verticalFrame.yPt + verticalFrame.heightPt * pctPosV + offsetYPt
    : run.anchorYAlign === 'center'
      ? verticalFrame.yPt + (verticalFrame.heightPt - heightPt) / 2
      : run.anchorYAlign === 'bottom'
        || (run.anchorYAlign === 'outside' && !evenPage)
        || (run.anchorYAlign === 'inside' && evenPage)
        ? verticalFrame.yPt + verticalFrame.heightPt - heightPt
        : verticalFrame.yPt + offsetYPt;
  return { xPt, yPt, widthPt, heightPt };
}

function resolvedShapeLayoutRect(
  shape: Extract<ParagraphAcquisitionInput['runs'][number], { type: 'shape' }>,
  options: ParagraphAcquisitionOptions,
): LayoutRect {
  return resolvedPublicAnchorLayoutRect(shape, options) ?? {
    xPt: shape.anchorXPt + (shape.anchorXFromMargin ? options.placement.paragraphXPt : 0),
    yPt: shape.anchorYPt + (shape.anchorYFromPara ? options.placement.startYPt : 0),
    widthPt: shape.widthPt,
    heightPt: shape.heightPt,
  };
}

/** The 3-D shading of a VML horizontal rule (Part 4 §19.1.2, `o:hrnoshade`
 * false), WORD_VML_HORIZONTAL_RULE_SHADING: after the fill, a 0.24pt groove
 * inside the edges, top and left #A0A0A0, bottom and right #E3E3E3, painted
 * so that the top-right corner is dark and the bottom-left light. */
function horizontalRuleShading(rect: LayoutRect): DrawingPaintCommand[] {
  const shadow = '#a0a0a0';
  const light = '#e3e3e3';
  const acrossX = Math.min(HORIZONTAL_RULE_GROOVE_PT, rect.widthPt);
  const acrossY = Math.min(HORIZONTAL_RULE_GROOVE_PT, rect.heightPt);
  return [
    { kind: 'fill-rect', fill: light, rect: { ...rect, xPt: rect.xPt + rect.widthPt - acrossX, widthPt: acrossX } },
    { kind: 'fill-rect', fill: shadow, rect: { ...rect, widthPt: acrossX } },
    { kind: 'fill-rect', fill: shadow, rect: { ...rect, heightPt: acrossY } },
    { kind: 'fill-rect', fill: light, rect: { ...rect, yPt: rect.yPt + rect.heightPt - acrossY, heightPt: acrossY } },
  ];
}

/** WORD_VML_HORIZONTAL_RULE_SHADING groove thickness, in points. */
const HORIZONTAL_RULE_GROOVE_PT = 0.24;

function drawingForShape(
  shape: Extract<ParagraphAcquisitionInput['runs'][number], { type: 'shape' }>,
  rect: LayoutRect,
  options: ParagraphAcquisitionOptions,
  runIndex: number,
  inline = false,
): DrawingLayout {
  const source = runSource(options.source, runIndex);
  const plan = planShapeDrawing(
    shape,
    rect,
    options.environment.layoutServices?.text,
    shape.vmlTextPathInput,
    shape.fill?.fillType === 'image'
      ? imageResourceKey(source, shape.fill.imagePath)
      : undefined,
    undefined,
    shape.vmlPicture ? vmlPictureResourceKey(source, shape.vmlPicture.imagePath) : undefined,
    shape.vmlStrokeFill ? vmlStrokeResourceKey(source, shape.vmlStrokeFill.imagePath) : undefined,
    vmlEdgeResourceKey(source),
  );
  const commands = [
    ...(plan.status === 'planned' ? plan.before ?? [] : []), plan.command,
    ...(shape.horizontalRule && !shape.horizontalRule.noShade ? horizontalRuleShading(rect) : []),
  ];
  const diagnostics = shapePlanDiagnostics(plan, source);
  return {
    kind: 'drawing', id: `${options.id}:drawing:${runIndex}`, source,
    flowDomainId: options.flowDomainId, flowBounds: rect, inkBounds: shadowInkBounds(plan.status === 'planned' ? plan.before ?? [] : [], rect), advancePt: 0,
    ordinaryFlow: false,
    commands,
    ...(diagnostics.length === 0 ? {} : { diagnostics }),
    ...(!inline ? { anchorLayer: {
      occurrenceId: `public-shape:${options.id}:${runIndex}`,
      behindDoc: shape.behindDoc === true,
      relativeHeight: Number.isFinite(shape.zOrder) ? shape.zOrder : runIndex,
      sourceOrder: runIndex,
      horizontalOwnership: shape.anchorXRelativeFrom === 'character'
        || shape.anchorXRelativeFrom === 'column'
        ? 'host' : 'page',
      verticalOwnership: shape.anchorYRelativeFrom === 'paragraph'
        || shape.anchorYRelativeFrom === 'line'
        || shape.anchorYRelativeFrom === 'character'
        || (!shape.anchorYRelativeFrom && shape.anchorYFromPara)
        ? 'host' : 'page',
    } } : {}),
  };
}

function publicAnchoredResourceDrawing(
  run: Extract<ParagraphAcquisitionInput['runs'][number], { type: 'image' | 'chart' }>,
  options: ParagraphAcquisitionOptions,
  runIndex: number,
): DrawingLayout | null {
  if (!run.anchor || run.anchorAcquisitionInput) return null;
  const rect = resolvedPublicAnchorLayoutRect(run, options);
  if (!rect) return null;
  const verticalReference = run.anchorYRelativeFrom ?? (run.anchorYFromPara ? 'paragraph' : 'page');
  const source = runSource(options.source, runIndex);
  return {
    kind: 'drawing', id: `${options.id}:public-anchor-drawing:${runIndex}`, source,
    flowDomainId: options.flowDomainId, flowBounds: rect, inkBounds: rect,
    advancePt: 0, ordinaryFlow: false,
    commands: [{
      kind: 'resource',
      resourceKind: run.type,
      resourceKey: run.type === 'image'
        ? imageResourceKey(source, run.imagePath) : chartResourceKey(source),
      rect,
      ...(options.environment.verticalPageFrame
        ? {
            orientation: uprightPageResourceOrientation(
              options.environment.verticalPageFrame,
              options.environment.pageWritingMode,
            )!,
          }
        : {}),
    }],
    anchorLayer: {
      occurrenceId: `public-anchor:${options.id}:${runIndex}`,
      behindDoc: false,
      relativeHeight: runIndex,
      sourceOrder: runIndex,
      horizontalOwnership: 'page',
      verticalOwnership: verticalReference === 'paragraph' ? 'host' : 'page',
    },
  };
}

type AnchoredPayloadRun = Extract<
  ParagraphAcquisitionInput['runs'][number],
  { type: 'image' | 'chart' | 'shape' | 'unavailableDrawing' }
> & Readonly<{ anchorAcquisitionInput?: import('./anchor-input.js').AnchorAcquisitionInput }>;

function anchoredPayloadRun(
  run: ParagraphAcquisitionInput['runs'][number],
): run is AnchoredPayloadRun {
  return (
    run.type === 'image'
    || run.type === 'chart'
    || run.type === 'shape'
    || run.type === 'unavailableDrawing'
  )
    && run.anchorAcquisitionInput !== undefined;
}

function rectanglePolygon(rect: LayoutRect): readonly PointPt[] {
  return [
    { xPt: rect.xPt, yPt: rect.yPt },
    { xPt: rect.xPt + rect.widthPt, yPt: rect.yPt },
    { xPt: rect.xPt + rect.widthPt, yPt: rect.yPt + rect.heightPt },
    { xPt: rect.xPt, yPt: rect.yPt + rect.heightPt },
  ];
}

function resizeDerivedAnchorRect(
  derived: LayoutRect,
  authored: LayoutRect,
  effective: LayoutRect,
): LayoutRect {
  const leftPt = authored.xPt - derived.xPt;
  const topPt = authored.yPt - derived.yPt;
  const rightPt = derived.xPt + derived.widthPt - authored.xPt - authored.widthPt;
  const bottomPt = derived.yPt + derived.heightPt - authored.yPt - authored.heightPt;
  return {
    xPt: effective.xPt - leftPt,
    yPt: effective.yPt - topPt,
    widthPt: Math.max(0, effective.widthPt + leftPt + rightPt),
    heightPt: Math.max(0, effective.heightPt + topPt + bottomPt),
  };
}

/** Keep DrawingML commands in an upright physical, drawing-local frame and map
 * them into the logical page with the section coordinate space's canonical
 * inverse around the anchor's retained centre. Shape geometry and owned text
 * then share one orientation for both vertical-rl and vertical-lr sections. */
function uprightPhysicalDrawingTransform(
  rect: LayoutRect,
  physicalToLogical: Matrix2DData,
): Matrix2DData {
  return {
    a: physicalToLogical.a,
    b: physicalToLogical.b,
    c: physicalToLogical.c,
    d: physicalToLogical.d,
    e: rect.xPt + rect.widthPt / 2,
    f: rect.yPt + rect.heightPt / 2,
  };
}

function logicalRectToUprightDrawingLocal(
  rect: LayoutRect,
  transform: Matrix2DData,
): LayoutRect {
  const corners = [
    inverseMapAffinePoint(transform, rect),
    inverseMapAffinePoint(transform, {
      xPt: rect.xPt + rect.widthPt,
      yPt: rect.yPt,
    }),
    inverseMapAffinePoint(transform, {
      xPt: rect.xPt,
      yPt: rect.yPt + rect.heightPt,
    }),
    inverseMapAffinePoint(transform, {
      xPt: rect.xPt + rect.widthPt,
      yPt: rect.yPt + rect.heightPt,
    }),
  ];
  if (corners.some((point) => point === null)) {
    throw new Error('Upright drawing transform must be invertible');
  }
  const points = corners as readonly import('./types.js').PointPt[];
  const xPt = Math.min(...points.map((point) => point.xPt));
  const yPt = Math.min(...points.map((point) => point.yPt));
  return {
    xPt,
    yPt,
    widthPt: Math.max(...points.map((point) => point.xPt)) - xPt,
    heightPt: Math.max(...points.map((point) => point.yPt)) - yPt,
  };
}

function uprightDrawingLocalRectToLogical(
  rect: LayoutRect,
  transform: Matrix2DData,
): LayoutRect {
  return transformRect(transform, rect);
}

/** Project a complete upright DrawingML anchor result into section-logical
 * coordinates through the section writing mode's canonical affine inverse. */
export function projectPhysicalAnchorResult(
  result: Extract<AnchorFrameResult, { status: 'resolved' }>,
  physicalToLogical: Matrix2DData,
): Extract<AnchorFrameResult, { status: 'resolved' }> {
  const projectEdges = (edges: Readonly<{
    topPt: number; rightPt: number; bottomPt: number; leftPt: number;
  }>) => {
    const projected = transformRectEdges(physicalToLogical, {
      top: edges.topPt,
      right: edges.rightPt,
      bottom: edges.bottomPt,
      left: edges.leftPt,
    });
    return {
      topPt: projected.top,
      rightPt: projected.right,
      bottomPt: projected.bottom,
      leftPt: projected.left,
    };
  };
  return {
    ...result,
    // `resolveAnchorFrame` reports diagnostics in the physical wp:positionH/V
    // axes. The retained vertical-page frame swaps those axes, so ownership and
    // reference-frame diagnostics must travel with the geometry they describe.
    axes: {
      horizontal: result.axes.vertical,
      vertical: result.axes.horizontal,
    },
    geometry: {
      ...result.geometry,
      objectFrame: transformRect(physicalToLogical, result.geometry.objectFrame),
      inkBounds: transformRect(physicalToLogical, result.geometry.inkBounds),
      wrapBounds: result.geometry.wrapBounds
        ? transformRect(physicalToLogical, result.geometry.wrapBounds)
        : null,
      size: {
        horizontal: result.geometry.size.vertical,
        vertical: result.geometry.size.horizontal,
      },
      parentEffectExtent: projectEdges(result.geometry.parentEffectExtent),
      wrap: {
        ...result.geometry.wrap,
        distances: projectEdges(result.geometry.wrap.distances),
        distanceSources: transformRectEdges(
          physicalToLogical,
          result.geometry.wrap.distanceSources,
        ),
        effectExtent: projectEdges(result.geometry.wrap.effectExtent),
        ...(result.geometry.wrap.polygon ? {
          polygon: {
            ...result.geometry.wrap.polygon,
            points: result.geometry.wrap.polygon.points.map((point) =>
              transformPoint(physicalToLogical, point)),
          },
        } : {}),
      },
    },
  };
}

/** The stories whose drawings `word-wrapping-float-page-bottom-rise` measures. */
const PAGE_FLOW_STORIES: ReadonlySet<SourceRef['story']> = new Set(['body', 'header', 'footer']);

export function resizeResolvedAnchorGeometry(
  result: Extract<AnchorFrameResult, { status: 'resolved' }>,
  effectiveObjectFrame: LayoutRect,
): Extract<AnchorFrameResult, { status: 'resolved' }> {
  const authored = result.geometry.objectFrame;
  if (
    authored.xPt === effectiveObjectFrame.xPt
    && authored.yPt === effectiveObjectFrame.yPt
    && authored.widthPt === effectiveObjectFrame.widthPt
    && authored.heightPt === effectiveObjectFrame.heightPt
  ) return result;
  const scaleX = authored.widthPt === 0 ? 1 : effectiveObjectFrame.widthPt / authored.widthPt;
  const scaleY = authored.heightPt === 0 ? 1 : effectiveObjectFrame.heightPt / authored.heightPt;
  const polygon = result.geometry.wrap.polygon;
  return {
    ...result,
    geometry: {
      ...result.geometry,
      objectFrame: effectiveObjectFrame,
      inkBounds: resizeDerivedAnchorRect(result.geometry.inkBounds, authored, effectiveObjectFrame),
      wrapBounds: result.geometry.wrapBounds
        ? resizeDerivedAnchorRect(result.geometry.wrapBounds, authored, effectiveObjectFrame)
        : null,
      wrap: {
        ...result.geometry.wrap,
        polygon: polygon ? {
          ...polygon,
          points: polygon.points.map((point) => ({
            xPt: effectiveObjectFrame.xPt + (point.xPt - authored.xPt) * scaleX,
            yPt: effectiveObjectFrame.yPt + (point.yPt - authored.yPt) * scaleY,
          })),
        } : null,
      },
    },
  };
}


const TEXT_REFERENCE_FRAMES: ReadonlySet<string> = new Set(['column', 'character', 'paragraph', 'line']);

/** word-page-anchor-region-registration: whether a drawing of a horizontal
 * page is placed from the page or its margins on both axes. */
export function isPlacedFromPage(result: AnchorFrameResult): boolean {
  return result.status === 'resolved' && [result.axes.horizontal, result.axes.vertical].every((axis) =>
    axis.status === 'resolved' && !TEXT_REFERENCE_FRAMES.has(axis.referenceFrame));
}

/** `frames` with other side margins (word-page-anchor-region-registration). */
export function withSideMargins<Frames extends Pick<AnchorReferenceFramesInput, 'page' | 'margin'>>(
  frames: Frames,
  { marginLeft, marginRight }: Readonly<{ marginLeft: number; marginRight: number }>,
): Frames {
  return frames.page && frames.margin ? {
    ...frames,
    margin: { ...frames.margin, xPt: marginLeft, widthPt: Math.max(0, frames.page.widthPt - marginLeft - marginRight) },
  } : frames;
}

export function anchorAxisOwnership(
  result: Extract<AnchorFrameResult, { status: 'resolved' }>,
  axis: 'horizontal' | 'vertical',
  layoutInCell = false,
): 'page' | 'host' {
  const diagnostic = result.axes[axis];
  if (diagnostic.status !== 'resolved') return 'host';
  // ECMA-376 Part 1 §20.4.2.3: a layoutInCell object is positioned in the
  // existing cell. Cell acquisition resolves both axes in that local content
  // band, so the coordinates must travel with the host when the retained table
  // is placed on the page.
  if (layoutInCell) return 'host';
  // A projected vertical-page result carries the physical positionH
  // diagnostic on its logical block axis. There the `column` frame starts at
  // the anchor paragraph's block-start edge (verticalSectionReferenceFrames),
  // so that axis follows the host.
  if (diagnostic.referenceFrame === 'column' && diagnostic.axis !== axis) return 'host';
  return diagnostic.referenceFrame === 'paragraph'
    || diagnostic.referenceFrame === 'line'
    || diagnostic.referenceFrame === 'character'
    ? 'host'
    : 'page';
}

/**
 * How far an anchored drawing resolved at `rect` moves for what it may not
 * cover: the drawings it collides with (ECMA-376 §20.4.2.3, `allowOverlap`
 * false) and, for a wrapped drawing where upright block tables are in place
 * (`uprightTables`), those tables. The paragraph's own acquisition and the
 * page-start prescan of a page-positioned drawing both place it with this,
 * so the exclusion registered when the page starts is where the drawing
 * lies.
 *
 * `word-vertical-section-upright-block-table`: the tables and the drawings
 * are cleared in one search (uprightDrawingMovePt), so clearing one never
 * leaves the drawing over the other. Where no place it tries is on the
 * page, the drawing takes its place among the drawings alone, as where no
 * table is, if that place is on the page, and otherwise keeps its position:
 * no move takes a drawing off its page. `clearOfTables`: the search moved
 * it.
 */
export function anchorObstacleMove(input: Readonly<{
  occurrenceId: string;
  /** The drawing's frame and text exclusion as resolved. */
  rect: LayoutRect;
  exclusionBounds: LayoutRect;
  /** The drawings it may not cover (anchorCollisionBlockers). `near`, when
   * given, returns those of them that can meet a rectangle, so the search
   * reads only the drawings near its current place. */
  blockers: () => readonly FloatPlacementParticipant[];
  near?: (current: LayoutRect) => readonly LayoutRect[];
  /** The inline end of the drawing's page or cell, and the block end of its page. */
  inlineEndPt: number;
  blockEndPt: number;
  uprightTables?: Readonly<{
    index: UprightBlockPageIndex | undefined; planned?: readonly LayoutRect[]; clearancePt: number;
  }>;
}>): Readonly<{ xPt: number; yPt: number; clearOfTables: boolean }> {
  const { occurrenceId, rect } = input;
  if (input.uprightTables) {
    const move = uprightDrawingMovePt(
      input.uprightTables.index, Number.POSITIVE_INFINITY, rect,
      {
        inlineEndPt: input.inlineEndPt, blockEndPt: input.blockEndPt,
        tableClearancePt: input.uprightTables.clearancePt,
      },
      input.uprightTables.planned, input.near ?? input.blockers().map((blocker) => blocker.bounds),
    );
    if (move) return { ...move, clearOfTables: move.xPt !== 0 || move.yPt !== 0 };
  }
  const none = { xPt: 0, yPt: 0, clearOfTables: false };
  const blockers = input.blockers();
  if (blockers.length === 0) return none;
  const { displacement } = resolveFloatPlacement({
    moving: {
      occurrenceId,
      kind: 'drawingml',
      paragraphId: 1,
      bounds: rect,
      exclusionBounds: input.exclusionBounds,
    },
    blockers,
    avoidance: { kind: 'drawingml-normative' },
    rightBoundaryPt: input.inlineEndPt,
  });
  // Where upright tables are in place, a place among the drawings alone is
  // taken only on the page; past its end the drawing keeps its position.
  if (input.uprightTables && (rect.xPt + displacement.xPt + rect.widthPt > input.inlineEndPt
    || rect.yPt + displacement.yPt + rect.heightPt > input.blockEndPt)) return none;
  return { xPt: displacement.xPt, yPt: displacement.yPt, clearOfTables: false };
}

/** The drawings an anchored drawing may not cover, among those accepted
 * before it (`externalCollisions`, of other paragraphs, and
 * `sameParagraphCollisions`). None for a drawing that may overlap. */
export function anchorCollisionBlockers(input: Readonly<{
  occurrenceId: string;
  allowOverlap: boolean;
  relativeHeight: number;
  /** Whether its block axis follows the page or its host (anchorAxisOwnership). */
  verticalOwnership: 'page' | 'host';
  externalCollisions: readonly DrawingMLCollisionEntryPt[];
  sameParagraphCollisions: readonly DrawingMLCollisionEntryPt[];
}>): FloatPlacementParticipant[] {
  if (input.allowOverlap) return [];
  // ECMA-376 §20.4.2.3: object collision is independent of text wrapping.
  // A drawing that may overlap keeps its resolved position; one that may
  // not is displaced for every object accepted before it. The objects of
  // its own paragraph are blockers except under
  // `word-lower-layer-same-paragraph-anchor-composition`.
  const sameParagraphBlockers = input.sameParagraphCollisions.filter((entry) =>
    !wordPreservesLowerLayerSameParagraphComposition(
      input.verticalOwnership,
      input.relativeHeight,
      entry.relativeHeight,
    ));
  return [...input.externalCollisions, ...sameParagraphBlockers]
    .filter((entry) => entry.occurrenceId !== input.occurrenceId)
    .map((entry) => ({
      occurrenceId: entry.occurrenceId,
      kind: 'drawingml',
      paragraphId: 0,
      bounds: entry.bounds,
      exclusionBounds: entry.bounds,
    }));
}

interface AnchorLineReference {
  readonly bounds: LayoutRect;
  readonly firstLine: boolean;
}

interface AcquiredAnchorOccurrence {
  readonly result: AnchorFrameResult;
  readonly drawing?: DrawingLayout;
  readonly exclusion?: WrapExclusion;
  readonly collision?: DrawingMLCollisionEntryPt;
  readonly cellContainmentBounds?: LayoutRect;
  readonly textBoxes: readonly TextBoxLayout[];
  readonly hostLineIndex: number;
  readonly hostRange: import('./types.js').TextRange;
}

function usesCarriedNoteMargin(input: AnchorAcquisitionInput | undefined): boolean {
  return input?.storyPagePosition === true && input.vertical.relativeFrom === 'margin'
    && (input.vertical.choice.kind === 'align' || input.vertical.choice.kind === 'percent');
}

/** WORD_ROTATED_CELL_FLOATING_PICTURE: the turn of the rotated cell that
 * holds this anchor, when the anchor is one the rule covers. */
function rotatedCellPictureTurn(
  payloads: readonly Readonly<{ run: AnchoredPayloadRun }>[],
  options: ParagraphAcquisitionOptions,
): import('./types.js').UprightResourceOrientation | undefined {
  const run = payloads[0]!.run;
  const anchor = run.anchorAcquisitionInput!;
  return run.type === 'image' && anchor.group === null && anchor.vml !== true
    && anchor.behavior.layoutInCell === true && options.anchorCellBounds !== undefined
    && options.environment.verticalPageFrame !== true
    ? options.environment.verticalCellPictureTurn : undefined;
}

function acquireAnchorOccurrence(
  occurrenceId: string,
  payloads: readonly Readonly<{ run: AnchoredPayloadRun; runIndex: number }>[],
  lines: readonly LineLayout[],
  paragraph: ParagraphAcquisitionInput,
  options: ParagraphAcquisitionOptions,
  paragraphHeightPt: number,
  externalExclusions: readonly WrapExclusion[],
  sameParagraphExclusions: readonly WrapExclusion[],
  externalCollisions: readonly DrawingMLCollisionEntryPt[],
  sameParagraphCollisions: readonly DrawingMLCollisionEntryPt[],
  /** Every anchor occurrence of this paragraph, computed once per paragraph. */
  paragraphOccurrenceIds: ReadonlySet<string>,
  /** First-line content top before any float moves the line down. */
  contentStartYPt: number,
  lineReference?: AnchorLineReference,
): AcquiredAnchorOccurrence | null {
  let hostLineIndex = -1;
  let host: Extract<ParagraphPlacement, { kind: 'anchor-host' }> | undefined;
  for (let lineIndex = 0; lineIndex < lines.length; lineIndex += 1) {
    const found = lines[lineIndex]?.placements.find((placement) =>
      placement.kind === 'anchor-host' && placement.anchorOccurrenceId === occurrenceId);
    if (found?.kind === 'anchor-host') {
      hostLineIndex = lineIndex;
      host = found;
      break;
    }
  }
  if (!host || hostLineIndex < 0) return null;
  const ordered = [...payloads].sort((a, b) =>
    (a.run.anchorAcquisitionInput?.group?.sourceIndex ?? 0)
      - (b.run.anchorAcquisitionInput?.group?.sourceIndex ?? 0)
    || a.runIndex - b.runIndex);
  const outer = ordered[0];
  if (!outer?.run.anchorAcquisitionInput) return null;
  const line = lines[hostLineIndex]!;
  const referenceBounds = lineReference?.bounds ?? line.bounds;
  const referenceIsFirstLine = lineReference?.firstLine ?? (hostLineIndex === 0);
  // ECMA-376 §17.6.20 + §20.4.3.x: anchor positionH/V and extent describe the
  // upright physical drawing layer, while retained body flow is
  // section-logical. Resolve against physical page/margin frames, then
  // project the complete resolved geometry once before wrap/collision/paint.
  const storyPagePosition = outer.run.anchorAcquisitionInput.storyPagePosition === true;
  const anchorFrames = storyPagePosition ? options.storyAnchorFrames ?? options.anchorFrames : options.anchorFrames;
  const physicalPage = options.environment.verticalPageFrame && anchorFrames?.page
    ? uprightPhysicalExtent(anchorFrames.page, options.environment.pageWritingMode)
    : undefined;
  const cellPictureTurn = rotatedCellPictureTurn(ordered, options);
  const cellLineLengthPt = options.anchorCellBounds?.widthPt ?? 0;
  const coordinateSpace = cellPictureTurn
    ? wordRotatedCellPictureSpace(cellPictureTurn, cellLineLengthPt)
    : physicalPage === undefined
      ? undefined
      : createSectionRegionCoordinateSpace(
          options.environment.pageWritingMode,
          physicalPage,
        );
  // The anchor's parent container for an unwrapped text body (its page
  // column), in the physical axes of the upright drawing frame when there is one.
  const parentContainer = anchorFrames?.column
    ? physicalPage !== undefined
      ? uprightPhysicalExtent(anchorFrames.column, options.environment.pageWritingMode!)
      : anchorFrames.column
    : undefined;
  // WORD_STORY_VML_PAGE_POSITION: a page-positioned note shape aligns in the
  // margin frame above the page's notes.
  const storyMarginBottomPt = storyPagePosition
    ? (usesCarriedNoteMargin(outer.run.anchorAcquisitionInput) ? options.carriedNoteMarginBottomPt : undefined)
      ?? options.storyAnchorMarginBottomPt
    : undefined;
  const baseFrames = storyMarginBottomPt !== undefined && anchorFrames?.margin
    ? {
        ...anchorFrames,
        margin: {
          ...anchorFrames.margin,
          heightPt: Math.max(0, Math.min(anchorFrames.margin.heightPt,
            storyMarginBottomPt - anchorFrames.margin.yPt)),
        },
      }
    : anchorFrames;
  const behavior = outer.run.anchorAcquisitionInput.behavior;
  const layoutInCellFrame = behavior.layoutInCellStatus === 'valid'
    && behavior.layoutInCell === true
    && options.anchorCellBounds !== undefined
    ? options.anchorCellBounds
    : null;
  const referenceFrames: AnchorReferenceFramesInput = coordinateSpace && baseFrames && !cellPictureTurn
    ? verticalSectionReferenceFrames({
        frames: baseFrames,
        logicalToPhysical: coordinateSpace.logicalToPhysical,
        writingMode: options.environment.pageWritingMode,
        cellBounds: layoutInCellFrame,
        paragraphTopPt: options.placement.startYPt,
        line: { ...line, bounds: referenceBounds },
        host,
        acquisition: outer.run.anchorAcquisitionInput,
      })
    : {
        page: baseFrames?.page
          ? layoutInCellFrame
            ? { ...baseFrames.page, ...layoutInCellFrame }
            : baseFrames.page
          : null,
        margin: baseFrames?.margin
          ? layoutInCellFrame
            ? { ...baseFrames.margin, ...layoutInCellFrame }
            : baseFrames.margin
          : null,
        column: baseFrames?.column
          ? layoutInCellFrame
            ? { ...baseFrames.column, ...layoutInCellFrame }
            : wordMode14ColumnOriginApplies(outer.run.anchorAcquisitionInput, options)
              ? {
                  ...baseFrames.column,
                  xPt: wordMode14ColumnLineStartOrigin(
                    baseFrames.column,
                    externalExclusions,
                    paragraphOccurrenceIds,
                    contentStartYPt,
                    lines[0]?.bounds.heightPt ?? 0,
                  ),
                }
              : baseFrames.column
          : null,
        paragraph: {
          xPt: options.placement.paragraphXPt,
          // `word-paragraph-anchor-pre-spacing-origin`
          yPt: options.placement.startYPt + (
            outer.run.anchorAcquisitionInput.vertical.relativeFrom === 'paragraph'
            && outer.run.anchorAcquisitionInput.wrap.kind === 'none'
            && behavior.allowOverlap === true
            && behavior.layoutInCell === true && options.anchorCellBounds !== undefined
            && options.environment.pageWritingMode === 'horizontal-tb'
              ? options.paragraphAnchorReferenceDeltaPt ?? 0 : 0
          ),
          widthPt: options.placement.availableWidthPt,
          heightPt: Math.max(0, paragraphHeightPt),
        },
        // WORD_GRID_PICTURE_LINE_ORIGIN keeps text leading separate from the
        // reference frame; paragraph ownership already precedes before-spacing.
        // The reference host index owns first-line policy. Distinct physical
        // lines can share a numeric top; equal coordinates do not transfer it.
        // Only posOffset was measured: translating the frame for wp:align would
        // also move the line's center/bottom edge, so alignment keeps the line.
        line: referenceIsFirstLine && options.context.lineGrid.active && outer.run.type === 'image'
          && outer.run.anchorAcquisitionInput.vertical.choice.kind === 'offset'
          ? { ...referenceBounds, yPt: wordGridPictureLineOriginPt(
              referenceBounds.yPt, options.placement.startYPt, contentStartYPt,
            ) }
          : referenceBounds,
        character: host.bounds,
        pageParity: baseFrames?.pageParity ?? null,
        pageBandDistances: baseFrames?.pageBandDistances ?? null,
      };
  // `word-layout-in-cell-reference-box`: in a horizontal section the page and
  // margin references of a layoutInCell object are the cell box, as tall as
  // the cell's authored content height grown to the object's own extent. The
  // object size keeps resolving against the frames the box replaces
  // (sizeFrames), so a size relative to the page or margin is not resolved
  // again against a box it has itself grown. The page band insets of `inside`
  // and `outside` (wordPageBandAlignInsetsPt) belong to the page, not the cell.
  // A VML shape (allowincell) is not the measured DrawingML layoutInCell
  // and keeps the frames it had before the rule.
  const objectSize = layoutInCellFrame && !coordinateSpace && options.anchorCellContentHeightPt !== null
    && outer.run.anchorAcquisitionInput.vml !== true
    ? resolveAnchorObjectSize(outer.run.anchorAcquisitionInput, referenceFrames) : null;
  let cellFrames: AnchorReferenceFramesInput | null = null;
  if (layoutInCellFrame && objectSize) {
    const effects = outer.run.anchorAcquisitionInput.parentEffectExtent;
    const cellBox = {
      ...layoutInCellFrame,
      heightPt: wordLayoutInCellReferenceHeightPt(
        options.anchorCellContentHeightPt ?? 0,
        objectSize.heightPt
          + (effects.topStatus === 'valid' ? effects.topPt ?? 0 : 0)
          + (effects.bottomStatus === 'valid' ? effects.bottomPt ?? 0 : 0),
      ),
    };
    cellFrames = {
      ...referenceFrames,
      page: referenceFrames.page ? { ...referenceFrames.page, ...cellBox } : null,
      margin: referenceFrames.margin ? { ...referenceFrames.margin, ...cellBox } : null,
      pageBandDistances: referenceFrames.pageBandDistances ? { headerPt: 0, footerPt: 0 } : null,
    };
  }
  if (cellPictureTurn) {
    cellFrames = wordRotatedCellPictureFrames(cellPictureTurn, cellLineLengthPt, options.placement.startYPt,
      resolveAnchorObjectSize(outer.run.anchorAcquisitionInput, referenceFrames)?.heightPt ?? 0);
  }
  // word-page-anchor-region-registration
  const bodyAnchor = !coordinateSpace && options.anchorCellBounds === undefined;
  const pageMargins = bodyAnchor ? options.pageOpeningMargins : undefined;
  const pageFrames = pageMargins ? withSideMargins(referenceFrames, pageMargins) : null;
  let acquiredResult = resolveAnchorFrame({
    acquisition: outer.run.anchorAcquisitionInput,
    frames: cellFrames ?? pageFrames ?? referenceFrames,
    ...(cellFrames || pageFrames ? { sizeFrames: referenceFrames } : {}),
  });
  const fromPage = bodyAnchor && isPlacedFromPage(acquiredResult);
  let cutByRotatedCell = false;
  if (cellPictureTurn) {
    cellFrames = null;
    if (acquiredResult.status === 'resolved' && acquiredResult.geometry.wrap.kind !== 'none') {
      const frame = acquiredResult.geometry.objectFrame;
      const { move, cut } = wordRotatedCellWrappingPicturePlacement(cellPictureTurn, cellLineLengthPt, frame,
        compatOf(options.environment).tableMode15Geometry, options.anchorCellExactRow === true);
      cutByRotatedCell = cut;
      acquiredResult = resizeResolvedAnchorGeometry(acquiredResult,
        { ...frame, xPt: frame.xPt + move.xPt, yPt: frame.yPt + move.yPt });
    }
  }
  // An overlay aligned in the cell box (cellTopVerticalAt below) is stated
  // from the content top and authored height of a whole cell. A fragment of
  // a row split across pages has neither, so there the overlay keeps the
  // frames it had before the rule: directly when the cell is known to be
  // such a fragment, otherwise through the translation retained for
  // paragraphInSplitRow.
  let splitRowTranslationPt: PointPt | undefined;
  if (cellFrames && acquiredResult.status === 'resolved'
    && acquiredResult.axes.vertical.status === 'resolved'
    && CELL_BOX_VERTICAL_FRAMES.has(acquiredResult.axes.vertical.referenceFrame)
    && !wordLayoutInCellOwnsRowContainment(behavior.allowOverlap === true, acquiredResult.geometry.wrap.kind)) {
    const unboxed = resolveAnchorFrame({ acquisition: outer.run.anchorAcquisitionInput, frames: referenceFrames });
    if (options.anchorCellSplitRow) {
      acquiredResult = unboxed;
      cellFrames = null;
    } else if (unboxed.status === 'resolved') {
      splitRowTranslationPt = {
        xPt: unboxed.geometry.objectFrame.xPt - acquiredResult.geometry.objectFrame.xPt,
        yPt: unboxed.geometry.objectFrame.yPt - acquiredResult.geometry.objectFrame.yPt,
      };
    }
  }
  if (acquiredResult.status !== 'resolved') {
    return { result: acquiredResult, textBoxes: [], hostLineIndex, hostRange: host.range };
  }
  const result = coordinateSpace === undefined
    ? acquiredResult
    : projectPhysicalAnchorResult(
        acquiredResult,
        coordinateSpace.physicalToLogical,
      );
  if (
    behavior.behindDocStatus !== 'valid'
    || behavior.relativeHeightStatus !== 'valid'
    || behavior.behindDoc === null
    || behavior.relativeHeight === null
  ) {
    throw new Error('resolved anchor frame must retain required CT_Anchor behavior');
  }
  const authoredRect = result.geometry.objectFrame;
  let uprightTransform = coordinateSpace === undefined
    ? undefined
    : uprightPhysicalDrawingTransform(authoredRect, coordinateSpace.physicalToLogical);
  const uprightEnvironment = uprightTransform ? {
    ...options.environment,
    // The section quarter turn is cancelled by the drawing frame. Text-box
    // direction now belongs only to a:bodyPr@vert, not w:sectPr@textDirection.
    verticalCJK: false,
    verticalPageFrame: false,
  } : options.environment;
  const commands: DrawingPaintCommand[] = [];
  const shadowCommands: DrawingPaintCommand[] = [];
  const diagnostics: LayoutDiagnostic[] = [];
  const textBoxes: TextBoxLayout[] = [];
  const textBoxIds: string[] = [];
  if (
    behavior.allowOverlapStatus !== 'valid'
    || behavior.allowOverlap === null
    || behavior.layoutInCellStatus !== 'valid'
    || behavior.layoutInCell === null
  ) {
    throw new Error('resolved anchor frame must retain overlap and cell behavior');
  }
  const allowOverlap = behavior.allowOverlap;
  const layoutInCell = behavior.layoutInCell;
  type ResolvedAnchor = Extract<AnchorFrameResult, { status: 'resolved' }>;
  const containsInCellAt = (placed: ResolvedAnchor): boolean => layoutInCell
    && options.anchorCellBounds !== undefined
    && wordLayoutInCellOwnsRowContainment(allowOverlap, placed.geometry.wrap.kind);
  // `word-layout-in-cell-reference-box`: an overlay aligned in the cell box
  // states its block coordinate from the cell content top. A drawing the row
  // contains, or one that wraps text, stays with its paragraph.
  const cellBoxVertical = cellFrames !== null
    && acquiredResult.axes.vertical.status === 'resolved'
    && CELL_BOX_VERTICAL_FRAMES.has(acquiredResult.axes.vertical.referenceFrame);
  const cellTopVerticalAt = (placed: ResolvedAnchor): boolean => cellBoxVertical && !containsInCellAt(placed);
  // The outer drawing's final placement. With `storyPageFrames` its text box
  // story's page-placed content (positioned tables of its tables) resolves
  // against those page frames (stated in the box's frame), so the placement
  // is repeated below until they are the ones it implies.
  const placeOuter = (storyPageFrames?: StoryPageFrames) => {
    const acquiredShapeTextBoxes = new Map<number, TextBoxLayout>();
    let placedRect = authoredRect;
    let placedUpright = uprightTransform;
    // Translation of the outer text box from the frame it was acquired in.
    let textBoxShift = { xPt: 0, yPt: 0 };
    if (outer.run.type === 'shape' && outer.run.anchorAcquisitionInput!.group === null) {
      const source = runSource(options.source, outer.runIndex);
      const textBoxRect = placedUpright
        ? logicalRectToUprightDrawingLocal(authoredRect, placedUpright)
        : authoredRect;
      const acquired = acquireShapeTextBoxLayout(outer.run, textBoxRect, {
        id: `${options.id}:anchor-textbox:${occurrenceId}:${outer.runIndex}`,
        source,
        flowDomainId: options.flowDomainId,
        context: options.context,
        measurer: options.measurer,
        environment: uprightEnvironment,
        input: outer.run.textBoxInput,
        acquireCompleteStory: options.acquireCompleteStory,
        ...(placedUpright ? { coordinateSpace: 'upright-physical' as const } : {}),
        ...(storyPageFrames ? { pageFrames: storyPageFrames } : {}),
        ...(parentContainer ? { parentContainer } : {}),
      });
      // The fitted text box keeps its anchor alignment. The acquired layout is
      // immutable retained geometry in textBoxRect's space (logical page, or the
      // upright drawing frame whose axes are the physical anchor axes), so the
      // alignment is a translation of that layout, not a second acquisition.
      const fitShift = acquired
        ? alignedAutofitTranslation(
            outer.run.anchorAcquisitionInput!,
            baseFrames?.pageParity ?? null,
            textBoxRect,
            acquired.flowBounds,
          )
        : { xPt: 0, yPt: 0 };
      const textBox = acquired && (fitShift.xPt !== 0 || fitShift.yPt !== 0)
        ? translateTextBox(acquired, fitShift)
        : acquired;
      textBoxShift = fitShift;
      if (textBox) {
        acquiredShapeTextBoxes.set(outer.runIndex, textBox);
        placedRect = placedUpright
          ? uprightDrawingLocalRectToLogical(textBox.flowBounds, placedUpright)
          : textBox.flowBounds;
      }
    }
    let placedResult = resizeResolvedAnchorGeometry(result, placedRect);
    const translateAnchor = (delta: Readonly<{ xPt: number; yPt: number }>): void => {
      placedRect = translateRect(placedRect, delta);
      if (placedUpright) placedUpright = {
        ...placedUpright,
        e: placedUpright.e + delta.xPt,
        f: placedUpright.f + delta.yPt,
      };
      else {
        const outerTextBox = acquiredShapeTextBoxes.get(outer.runIndex);
        if (outerTextBox) {
          acquiredShapeTextBoxes.set(
            outer.runIndex,
            translateTextBox(outerTextBox, delta),
          );
        }
        textBoxShift = {
          xPt: textBoxShift.xPt + delta.xPt,
          yPt: textBoxShift.yPt + delta.yPt,
        };
      }
      placedResult = resizeResolvedAnchorGeometry(result, placedRect);
    };
    // WORD_LATER_ANCHOR_EARLIER_LINE_WRAP: a drawing carried to this page keeps
    // the frame resolved when its anchor paragraph was first laid out.
    const frozenFrame = options.frozenAnchorFrames?.get(occurrenceId);
    if (frozenFrame) {
      const delta = { xPt: frozenFrame.xPt - placedRect.xPt, yPt: frozenFrame.yPt - placedRect.yPt };
      if (delta.xPt !== 0 || delta.yPt !== 0) translateAnchor(delta);
    }
    const liftPt = options.hostAnchorLiftsPt?.get(occurrenceId);
    if (liftPt !== undefined && liftPt !== 0) translateAnchor({ xPt: 0, yPt: -liftPt });
    const page = anchorFrames?.page;
    // A host-following drawing of a header or footer lies on the page through
    // its story's band, unknown until the story is placed (body-paginator.ts
    // composePageStories); a page-owned one never receives it.
    const bandPt = anchorAxisOwnership(placedResult, 'vertical') === 'page' ? 0
      : options.hostFlowPageTranslationPt?.yPt;
    if (page && bandPt !== undefined && options.anchorCellBounds === undefined
      && PAGE_FLOW_STORIES.has(options.source.story)
      && wordWrappingFloatsStayOnPage(compatOf(options.environment), physicalPage !== undefined)) {
      // Along the page's upright vertical; `acquiredResult` keeps those axes.
      const risePt = wordWrappingFloatPageRisePt({
        ...acquiredResult.geometry,
        objectFrame: coordinateSpace ? transformRect(coordinateSpace.logicalToPhysical, placedRect) : placedRect,
      }, physicalPage ? { yPt: 0, heightPt: physicalPage.heightPt }
        : { yPt: page.yPt - bandPt, heightPt: page.heightPt });
      const axes = coordinateSpace?.physicalToLogical;
      if (risePt > 0) translateAnchor(axes ? { xPt: -axes.c * risePt, yPt: -axes.d * risePt } : { xPt: 0, yPt: -risePt });
    }
    const wrapped = placedResult.geometry.wrapBounds !== null && placedResult.geometry.wrap.kind !== 'none';
    if (wrapped && page && anchorFrames?.margin && !physicalPage && options.anchorCellBounds === undefined
      && options.source.story === 'body' && anchorAxisOwnership(placedResult, 'vertical') === 'host') {
      const topPt = wordWrappingFloatMinTopPt(compatOf(options.environment), page, anchorFrames.margin);
      if (placedRect.yPt < topPt) translateAnchor({ xPt: 0, yPt: topPt - placedRect.yPt });
    }
    const moves = wrapped ? options.anchorReflowMoves : undefined;
    const held = moves?.held.get(occurrenceId);
    // `word-vertical-section-upright-block-table`: a drawing pinned for
    // this layout of its page lies where its text exclusion was registered
    // when the page started (body-paginator.ts).
    const pinnedFrame = options.pinnedAnchorFrames?.get(occurrenceId);
    if (pinnedFrame) {
      translateAnchor({ xPt: pinnedFrame.xPt - placedRect.xPt, yPt: pinnedFrame.yPt - placedRect.yPt });
      moves?.placed.set(occurrenceId, Object.freeze({ xPt: placedRect.xPt, yPt: placedRect.yPt, moved: false }));
    } else if (held && moves!.exact) {
      // The hold pass: the drawing lies where the last pass left it.
      translateAnchor({ xPt: held.xPt - placedRect.xPt, yPt: held.yPt - placedRect.yPt });
    } else {
      const uprightTables = wrapped ? options.uprightTables : undefined;
      // A drawing that a table has moved does not move back, along either
      // axis, when its own text wraps differently in a later pass.
      if (uprightTables && held && (held.xPt > placedRect.xPt || held.yPt > placedRect.yPt)) {
        translateAnchor({
          xPt: Math.max(0, held.xPt - placedRect.xPt),
          yPt: Math.max(0, held.yPt - placedRect.yPt),
        });
      }
      const move = anchorObstacleMove({
        occurrenceId,
        rect: placedRect,
        exclusionBounds: placedResult.geometry.wrapBounds ?? placedRect,
        blockers: () => anchorCollisionBlockers({
          occurrenceId,
          allowOverlap,
          relativeHeight: behavior.relativeHeight!,
          verticalOwnership: anchorAxisOwnership(
            placedResult, 'vertical', layoutInCell && options.anchorCellBounds !== undefined,
          ),
          externalCollisions,
          sameParagraphCollisions,
        }),
        inlineEndPt: layoutInCell && options.anchorCellBounds
          ? options.anchorCellBounds.xPt + options.anchorCellBounds.widthPt
          : page ? page.xPt + page.widthPt : Number.POSITIVE_INFINITY,
        blockEndPt: page ? page.yPt + page.heightPt : Number.POSITIVE_INFINITY,
        ...(uprightTables ? { uprightTables } : {}),
      });
      if (move.xPt !== 0 || move.yPt !== 0) translateAnchor(move);
      moves?.placed.set(occurrenceId, Object.freeze({
        xPt: placedRect.xPt, yPt: placedRect.yPt,
        moved: uprightTables !== undefined && (held !== undefined || move.clearOfTables),
      }));
    }
    return Object.freeze({
      acquiredShapeTextBoxes,
      rect: placedRect,
      uprightTransform: placedUpright,
      effectiveResult: placedResult,
      textBoxShift,
    });
  };
  type PlacedOuter = ReturnType<typeof placeOuter>;
  // Page frames of the outer text box's story (story-page-frames.ts): the
  // destination page frames carried back through the drawing's final
  // placement into the box's frame — its upright drawing transform, autofit
  // alignment and anchor translations, then the translation host-following
  // axes still receive (hostFlowPageTranslationPt; page-owned axes receive
  // none, paint undoes it). Without that translation (a table cell before its
  // pagination places it) a host-following drawing's page is unknown here.
  const hostFlow = options.hostFlowPageTranslationPt;
  const hostBase = options.hostPageFrames !== undefined
    ? options.hostPageFrames
    // The story frames are composed in the section-logical page frame.
    : anchorFrames?.page && anchorFrames.margin
      ? { page: anchorFrames.page, margin: anchorFrames.margin }
      : null;
  const storyFramesFor = (placed: PlacedOuter): StoryPageFrames | null => {
    if (!hostBase) return null;
    const inCell = layoutInCell && options.anchorCellBounds !== undefined;
    const follows = {
      horizontal: anchorAxisOwnership(placed.effectiveResult, 'horizontal', inCell) === 'host',
      vertical: anchorAxisOwnership(placed.effectiveResult, 'vertical', inCell) === 'host',
    };
    if ((follows.horizontal || follows.vertical) && !hostFlow) return null;
    // An overlay placed from the cell content top is painted and indexed
    // from there (page-layers.ts), so its story's page frames come back
    // through that origin, not through the paragraph's.
    const fromCellTop = cellTopVerticalAt(placed.effectiveResult);
    if (follows.vertical && fromCellTop && hostFlow!.cellContentTopPt === undefined) return null;
    const toPage = composeAffine(
      translationAffine(
        follows.horizontal ? hostFlow!.xPt : 0,
        follows.vertical ? fromCellTop ? hostFlow!.cellContentTopPt! : hostFlow!.yPt : 0,
      ),
      composeAffine(
        placed.uprightTransform ?? { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 },
        translationAffine(placed.textBoxShift.xPt, placed.textBoxShift.yPt),
      ),
    );
    return storyPageFramesThrough(hostBase, toPage);
  };
  let placedOuter = placeOuter();
  const ownsBandDependentStory = placedOuter.acquiredShapeTextBoxes.get(outer.runIndex)
    ?.story.bandDependent === true;
  const startFrames = ownsBandDependentStory ? storyFramesFor(placedOuter) : null;
  if (startFrames) {
    try {
      // Exact fixed point (solveStoryPageFrames); the limit is a resource
      // guard only.
      placedOuter = solveStoryPageFrames(startFrames, (frames) => {
        const placed = placeOuter(frames ?? undefined);
        return { value: placed, next: storyFramesFor(placed) };
      }, 16);
    } catch (error) {
      if (error instanceof ExactConvergenceError) {
        throw new LayoutInvariantError(
          'NON_CONVERGENCE',
          `anchored text-box page frames did not converge (${error.reason}; ${error.states.length} states)`,
        );
      }
      throw error;
    }
  }
  const { acquiredShapeTextBoxes, rect, effectiveResult } = placedOuter;
  uprightTransform = placedOuter.uprightTransform;
  for (const { run, runIndex } of ordered) {
    const source = runSource(options.source, runIndex);
    const acquisition = run.anchorAcquisitionInput as NonNullable<typeof run.anchorAcquisitionInput>;
    const commandRect = retainedAnchorChildFrame(acquisition, rect, coordinateSpace);
    const paintRect = uprightTransform
      ? logicalRectToUprightDrawingLocal(commandRect, uprightTransform)
      : commandRect;
    if (run.type === 'image') {
      commands.push({
        kind: 'resource', resourceKind: 'image',
        resourceKey: imageResourceKey(source, run.imagePath), rect: paintRect,
      });
    } else if (run.type === 'chart') {
      commands.push({
        kind: 'resource', resourceKind: 'chart',
        resourceKey: chartResourceKey(source), rect: paintRect,
      });
    } else if (run.type === 'unavailableDrawing') {
      commands.push({ kind: 'noop' });
      diagnostics.push(unavailableDrawingDiagnostic(run.resourceKind, source));
    } else {
      const plan = planRetainedAnchorShape(
        run,
        acquisition,
        paintRect,
        options.environment.layoutServices?.text,
        run.fill?.fillType === 'image'
          ? imageResourceKey(source, run.fill.imagePath)
          : undefined,
        undefined,
        run.vmlPicture ? vmlPictureResourceKey(source, run.vmlPicture.imagePath) : undefined,
        run.vmlStrokeFill ? vmlStrokeResourceKey(source, run.vmlStrokeFill.imagePath) : undefined,
        vmlEdgeResourceKey(source),
      );
      commands.push(...(plan.status === 'planned' ? plan.before ?? [] : []), plan.command);
      if (plan.status === 'planned') shadowCommands.push(...(plan.before ?? []));
      diagnostics.push(...shapePlanDiagnostics(plan, source));
      const textBoxId = `${options.id}:anchor-textbox:${occurrenceId}:${runIndex}`;
      const textBox = acquiredShapeTextBoxes.get(runIndex) ?? acquireShapeTextBoxLayout(run, paintRect, {
        id: textBoxId,
        source,
        flowDomainId: options.flowDomainId,
        context: options.context,
        measurer: options.measurer,
        environment: uprightEnvironment,
        input: run.textBoxInput,
        acquireCompleteStory: options.acquireCompleteStory,
        ...(uprightTransform ? { coordinateSpace: 'upright-physical' as const } : {}),
        ...(parentContainer ? { parentContainer } : {}),
      });
      if (textBox) {
        textBoxes.push(textBox);
        textBoxIds.push(textBoxId);
      }
    }
  }
  const containsInCell = containsInCellAt(effectiveResult);
  // Ownership says how the resolved drawing translates. Inside/outside
  // position and size references can still read page parity in a cell.
  const readsPageParity = layoutInCellFrame !== null && (
    Object.values(effectiveResult.axes).some((axis) => axis.status === 'resolved'
      && (axis.pageParity !== null || axis.relativeFrom === 'insideMargin' || axis.relativeFrom === 'outsideMargin'))
    || Object.values(effectiveResult.geometry.size).some((size) => size.source === 'relative'
      && (size.relativeFrom === 'insideMargin' || size.relativeFrom === 'outsideMargin'))
  );
  const drawing: DrawingLayout = {
    kind: 'drawing',
    id: `${options.id}:anchor-drawing:${occurrenceId}`,
    source: runSource(options.source, outer.runIndex),
    flowDomainId: options.flowDomainId,
    flowBounds: rect,
    inkBounds: shadowInkBounds(shadowCommands, effectiveResult.geometry.inkBounds, uprightTransform),
    advancePt: 0,
    ordinaryFlow: false,
    ...(uprightTransform ? {
      orientation: 'upright-physical' as const,
      transform: uprightTransform,
    } : {}),
    commands,
    ...(diagnostics.length === 0 ? {} : { diagnostics: Object.freeze(diagnostics) }),
    anchorLayer: {
      occurrenceId,
      behindDoc: behavior.behindDoc,
      relativeHeight: behavior.relativeHeight,
      sourceOrder: outer.runIndex,
      ...(readsPageParity ? { pageDependent: true as const } : {}),
      ...(fromPage ? { placedFromPage: true as const } : {}),
      horizontalOwnership: anchorAxisOwnership(
        effectiveResult,
        'horizontal',
        behavior.layoutInCell && options.anchorCellBounds !== undefined,
      ),
      verticalOwnership: anchorAxisOwnership(
        effectiveResult,
        'vertical',
        behavior.layoutInCell && options.anchorCellBounds !== undefined,
      ),
      ...(behavior.layoutInCell && options.anchorCellBounds
        ? { layoutInCell: true as const }
        : {}),
      ...(containsInCell ? { cellContainment: true as const } : {}),
      ...(cellPictureTurn && !cutByRotatedCell ? { escapesRotatedCellClip: true as const } : {}),
      ...(cellTopVerticalAt(effectiveResult) ? {
        cellTopVertical: true as const,
        ...(splitRowTranslationPt ? { splitRowTranslationPt } : {}),
      } : {}),
      ...(options.anchorCellBounds && wordExactRowDrawingKeepsBlockIntervalOnly({
        layoutInCell: behavior.layoutInCell,
        drawingMlGroupMember: outer.run.anchorAcquisitionInput.group !== null,
      }) ? { exactRowBlockClip: true as const } : {}),
      ...(outer.run.anchorAcquisitionInput.storyPagePosition === true
        ? { storyPagePosition: true as const } : {}),
    },
    ...(textBoxIds.length ? { textBoxIds } : {}),
  };
  const wrapBounds = effectiveResult.geometry.wrapBounds;
  const wrapOwnership = anchorAxisOwnership(
    effectiveResult,
    'vertical',
    behavior.layoutInCell && options.anchorCellBounds !== undefined,
  );
  const { headerWrapBand } = options;
  const storyShiftPt = typeof headerWrapBand === 'number' && wrapOwnership === 'page' ? -headerWrapBand : 0;
  const wrapPolygon = wrapBounds ? effectiveResult.geometry.wrap.polygon?.points ?? rectanglePolygon(wrapBounds) : [];
  const exclusion = wrapBounds && effectiveResult.geometry.wrap.kind !== 'none'
    && typeof headerWrapBand !== 'string' ? {
    id: `${options.id}:anchor-exclusion:${occurrenceId}`,
    wrap: effectiveResult.geometry.wrap.kind,
    ...(effectiveResult.geometry.wrap.side
      ? { wrapSide: effectiveResult.geometry.wrap.side }
      : {}),
    bounds: storyShiftPt === 0 ? wrapBounds : { ...wrapBounds, yPt: wrapBounds.yPt + storyShiftPt },
    polygon: storyShiftPt === 0 ? wrapPolygon
      : wrapPolygon.map((point) => ({ ...point, yPt: point.yPt + storyShiftPt })),
    anchorOccurrenceId: occurrenceId,
    ...(options.anchorLineExemptions?.has(occurrenceId)
      ? { anchorLineExemptTopPt: options.anchorLineExemptions.get(occurrenceId)! }
      : {}),
    ...(effectiveResult.geometry.wrap.kind === 'tight'
      && compatOf(options.environment).mode14TightAnchor
      ? { wordMode14TightAnchor: true }
      : {}),
    // Stated in the story, it moves with the story.
    verticalOwnership: storyShiftPt === 0 ? wrapOwnership : 'host',
  } satisfies WrapExclusion : undefined;
  const collision: DrawingMLCollisionEntryPt = {
    occurrenceId,
    bounds: rect,
    horizontalOwnership: anchorAxisOwnership(
      effectiveResult,
      'horizontal',
      behavior.layoutInCell && options.anchorCellBounds !== undefined,
    ),
    verticalOwnership: anchorAxisOwnership(
      effectiveResult,
      'vertical',
      behavior.layoutInCell && options.anchorCellBounds !== undefined,
    ),
    ...(behavior.relativeHeight !== null
      ? { relativeHeight: behavior.relativeHeight }
      : {}),
  };
  return {
    result: effectiveResult, drawing, exclusion, collision, textBoxes,
    ...(behavior.layoutInCell
      && wordLayoutInCellOwnsRowContainment(
        behavior.allowOverlap,
        effectiveResult.geometry.wrap.kind,
      )
      && options.anchorCellBounds
      ? { cellContainmentBounds: rect }
      : {}),
    hostLineIndex, hostRange: host.range,
  };
}

export type CompleteTextBoxStoryAcquirer = (
  request: Readonly<{
    source: SourceRef;
    container: FlowContainer;
    /** Parser-owned vertical-page drawings acquire their shape content in the
     * same upright local frame as the surrounding DrawingML geometry. */
    coordinateSpace?: 'section-logical' | 'upright-physical';
    /** The destination page and margin rectangles in the story's own
     * coordinates (StoryLayoutAcquisitionInput.pageFrames). */
    pageFrames?: StoryPageFrames;
  }>,
) => StoryLayout;

export interface ShapeTextBoxAcquisitionOptions {
  readonly id: string;
  readonly source: SourceRef;
  readonly flowDomainId: string;
  readonly context: ParagraphLayoutContext;
  readonly measurer: TextMeasurer;
  readonly environment: ParagraphMeasurementEnvironment;
  readonly input?: TextBoxAcquisitionInput;
  readonly acquireCompleteStory?: CompleteTextBoxStoryAcquirer;
  readonly coordinateSpace?: 'section-logical' | 'upright-physical';
  /**
   * The destination page and margin rectangles in the coordinates of `rect`
   * (the returned layout's, before the caller's own transforms), when the
   * caller knows how it places the box on the page. The story's page-placed
   * content then resolves through the box's own story placement as well
   * (acquireShapeTextBoxLayout).
   */
  readonly pageFrames?: StoryPageFrames;
  /**
   * The extent of the parent container of the shape's anchor (its page
   * column) in the physical axes of `rect`; only the extent is read. An
   * unwrapped body (bodyPr wrap="none") flows up to it
   * (WORD_UNWRAPPED_TEXT_BOX_PARENT_CONTAINER,
   * LIBRARY_UNWRAPPED_VERTICAL_TEXT_BOX_COLUMN_HEIGHT); absent, its lines
   * never break.
   */
  readonly parentContainer?: Readonly<{ widthPt: number; heightPt: number }>;
}

function textBoxParagraphContext(
  inherited: ParagraphLayoutContext,
  paragraph: ParagraphAcquisitionInput,
): ParagraphLayoutContext {
  const baseRtl = paragraph.bidi === true;
  const hasRuby = paragraph.runs.some((run) => run.type === 'text' && Boolean(run.ruby));
  const hasEastAsianText = paragraph.runs.some((run) =>
    run.type === 'text' && EAST_ASIAN_RE.test(run.text));
  // Whether the paragraph ends at a page or column break is its own fact,
  // never the host's (WORD_LINE_END_JUSTIFICATION). It never takes the host's
  // closing-mark policy (WORD_JUSTIFICATION_PUNCTUATION_HANG) either.
  // This compatibility shape is a separate paragraph; its host OFF toggle
  // and observed line-edge exception do not describe its own source. The
  // same transformation derives its established rules (mapKinsokuRuleFields).
  const {
    endsAtHardBreak: _hostEndsAtHardBreak,
    // The host's resolved marker geometry describes the host paragraph; a
    // numbered child resolves its own from its own indents and marker.
    numberingMarkerGeometry: _hostNumberingMarkerGeometry,
    ...host
  } = mapKinsokuRuleFields(inherited, ({ kinsoku, documentKinsoku }) => ({ kinsoku: documentKinsoku ?? kinsoku }));
  return {
    ...host,
    // The host's Latin-mark restriction (word-latin-line-end-marks-mode15) is
    // measured for the host's class, not for a text box: keep only on or off.
    ...(host.overflowPunct === undefined ? {} : { overflowPunct: host.overflowPunct !== false }),
    ...(paragraph.endsAtHardBreak === true ? { endsAtHardBreak: true as const } : {}),
    clipsHangingMark: true,
    // This compatibility model can include flattened WML text; its direction
    // provenance is not authoritative. Complete WML stories bypass this path.
    runDirectionUnauthored: true,
    rightIndentGrid: {
      ...inherited.rightIndentGrid,
      paragraphAllowsAdjustment: paragraph.adjustRightInd !== false,
    },
    physicalIndentLeftPt: baseRtl ? paragraph.indentRight : paragraph.indentLeft,
    physicalIndentRightPt: baseRtl ? paragraph.indentLeft : paragraph.indentRight,
    firstIndentPt: paragraph.indentFirst,
    lineSpacing: paragraph.lineSpacing,
    spaceBeforePt: paragraph.spaceBefore,
    spaceAfterPt: paragraph.spaceAfter,
    baseRtl,
    isJustified: jcIsFullyJustified(paragraph.alignment),
    stretchLastLine: jcStretchesLastLine(paragraph.alignment),
    tabStops: effectiveParagraphTabStops(paragraph),
    hasRuby,
    hasEastAsianText,
  };
}

type RetainedTextBoxVerticalMode = NonNullable<TextBoxLayout['verticalMode']>;

function retainedTextBoxVerticalMode(value: string | null | undefined): RetainedTextBoxVerticalMode | undefined {
  return wordTextBoxVerticalMode(value);
}

/** ECMA-376 §21.1.2.1.1 `CT_TextBodyProperties@anchor`: resolve the text
 * story's block-axis position inside the inset content rectangle. The offset is
 * retained in point-space story geometry so paint does not inspect the model or
 * reconstruct text-box alignment. */
function textBoxAnchorOffsetPt(
  anchor: string | null | undefined,
  availableExtentPt: number,
  storyExtentPt: number,
): number {
  const remainingPt = Math.max(0, availableExtentPt - storyExtentPt);
  if (anchor === 'b') return remainingPt;
  if (anchor === 'ctr') return remainingPt / 2;
  return 0;
}

/** WORD_FLIPPED_SHAPE_TEXT. Stacked WordArt was measured in issue #1668. */
function turnsTextUpsideDown(shape: TextBoxShape): boolean {
  void WORD_FLIPPED_SHAPE_TEXT;
  return Boolean(shape.flipV) && !shape.vmlTextBox && !shape.textUpright
    && (retainedTextBoxVerticalMode(shape.textVert) === undefined
      || shape.textVert === 'wordArtVert' || shape.textVert === 'wordArtVertRtl');
}

type TextBoxInsets = { topPt: number; rightPt: number; bottomPt: number; leftPt: number };

/** WORD_TEXT_BOX_PHYSICAL_INSETS: the physical lIns/tIns/rIns/bIns of
 * ECMA-376 §21.1.2.1.1 in the logical frame of a quarter-turned story.
 * mongolianVert keeps its established unrotated mapping (unmeasured). */
function textBoxLogicalInsets(physical: Readonly<TextBoxInsets>, mode: RetainedTextBoxVerticalMode | undefined): TextBoxInsets {
  if (mode === 'vert' || mode === 'eaVert') {
    return { topPt: physical.rightPt, rightPt: physical.bottomPt, bottomPt: physical.leftPt, leftPt: physical.topPt };
  }
  if (mode === 'vert270') {
    return { topPt: physical.leftPt, rightPt: physical.topPt, bottomPt: physical.rightPt, leftPt: physical.bottomPt };
  }
  return { ...physical };
}

function orientVerticalTextBoxParagraph(
  paragraph: ParagraphLayout,
  mode: RetainedTextBoxVerticalMode,
  innerBounds: LayoutRect,
  insets: Readonly<{ topPt: number; rightPt: number; bottomPt: number; leftPt: number }>,
  wordArt = false,
): ParagraphLayout {
  const eastAsianUpright = mode === 'eaVert' || mode === 'mongolianVert';
  const lines = paragraph.lines.map((line) => {
    const rubyReservePt = mode === 'mongolianVert' && wordArt
      ? line.placements.reduce((reserve, placement) => placement.kind === 'text' && placement.ruby
          ? Math.max(
              reserve,
              line.baselinePt - Math.min(
                line.baselinePt,
                ...placement.ruby.paintOps.map((operation) => operation.origin.yPt),
              ),
            )
          : reserve, 0)
      : 0;
    // A mongolianVert story's strips run in the reverse order; outside WordArt
    // each strip keeps its own arrangement (WORD_VERTICAL_LINE_CENTRED_BOX:
    // a centred box, its ruby toward the same edge), so the strip moves.
    const mirroredBaselinePt = mode !== 'mongolianVert'
      ? line.baselinePt
      : wordArt
        ? 2 * innerBounds.yPt + innerBounds.heightPt - line.baselinePt + rubyReservePt
        : 2 * innerBounds.yPt + innerBounds.heightPt + insets.bottomPt - insets.leftPt
          - (line.bounds.yPt + line.bounds.heightPt) + (line.baselinePt - line.bounds.yPt);
    const deltaYPt = mirroredBaselinePt - line.baselinePt;
    const mirroredY = line.bounds.yPt + deltaYPt;
    const placements = line.placements.map((placement) => {
      if (placement.kind !== 'text') {
        return 'bounds' in placement && placement.bounds
          ? { ...placement, bounds: { ...placement.bounds, yPt: placement.bounds.yPt + deltaYPt } }
          : placement;
      }
      const paintOps = eastAsianUpright
        ? eastAsianUprightPaintOps(placement, wordArt, wordArt ? 0 : uprightFrameSidewaysOffsetPt(placement))
        : placement.paintOps;
      const ruby = eastAsianUpright && !wordArt ? uprightFrameRuby(placement) : placement.ruby;
      return translatePlacementY({ ...placement, paintOps, ...(ruby ? { ruby } : {}) }, deltaYPt);
    });
    return {
      ...line,
      bounds: { ...line.bounds, yPt: mirroredY },
      baselinePt: line.baselinePt + deltaYPt,
      placements,
    };
  });
  return { ...paragraph, lines };
}

function orientVerticalTextBoxTable(
  table: import('./types.js').TableLayout,
  mode: RetainedTextBoxVerticalMode,
  wordArt = false,
): import('./types.js').TableLayout {
  const orientChild = (
    child: ParagraphLayout | import('./types.js').TableLayout,
    cellBounds: LayoutRect,
  ): ParagraphLayout | import('./types.js').TableLayout =>
    child.kind === 'paragraph'
      ? orientVerticalTextBoxParagraph(
          child,
          // A table cell owns its own horizontal line frame. Mongolian column
          // reflection belongs to the outer text-box story, while its glyphs
          // use the same upright/sideways rule as eaVert.
          mode === 'mongolianVert' ? 'eaVert' : mode,
          cellBounds,
          { topPt: 0, rightPt: 0, bottomPt: 0, leftPt: 0 },
          wordArt,
        )
      : orientVerticalTextBoxTable(child, mode, wordArt);
  const oriented: import('./types.js').TableLayout = {
    ...table,
    rows: table.rows.map((row) => ({
      ...row,
      cells: row.cells.map((cell) => ({
        ...cell,
        blocks: cell.blocks.map((block) => ({
          ...block,
          layout: orientChild(block.layout, cell.contentBounds),
        })),
      })),
    })),
  };
  const sourceMemo = new Map<
    import('./types.js').FloatingTablePlacementLayout,
    import('./types.js').FloatingTablePlacementLayout
  >();
  const orientSource = (
    placement: import('./types.js').FloatingTablePlacementLayout,
  ): import('./types.js').FloatingTablePlacementLayout => {
    const prior = sourceMemo.get(placement);
    if (prior) return prior;
    const result = {
      ...placement,
      child: orientVerticalTextBoxTable(placement.child, mode, wordArt),
    };
    sourceMemo.set(placement, result);
    return result;
  };
  const floatingTables = table.floatingTables?.map(orientSource);
  const resolvedFloatingTables = table.resolvedFloatingTables?.map(
    (placement) => {
      const source = orientSource(placement.source);
      return { ...placement, source, child: source.child };
    },
  );
  return {
    ...oriented,
    ...(floatingTables ? { floatingTables } : {}),
    ...(resolvedFloatingTables ? { resolvedFloatingTables } : {}),
  };
}

function orientVerticalTextBoxStory(
  story: StoryLayout,
  mode: RetainedTextBoxVerticalMode,
  innerBounds: LayoutRect,
  insets: Readonly<{ topPt: number; rightPt: number; bottomPt: number; leftPt: number }>,
  wordArt = false,
): StoryLayout {
  return {
    ...story,
    blocks: story.blocks.map((block) => {
      if (block.kind === 'paragraph') {
        return orientVerticalTextBoxParagraph(block, mode, innerBounds, insets, wordArt);
      }
      if (block.kind === 'table') return orientVerticalTextBoxTable(block, mode, wordArt);
      throw new Error(`Text-box story contains unsupported retained node: ${block.kind}`);
    }),
  };
}

function translateTextBoxStory(
  story: StoryLayout,
  deltaYPt: number,
  translateClipBounds = true,
): StoryLayout {
  if (deltaYPt === 0) return story;
  const delta = { xPt: 0, yPt: deltaYPt };
  return {
    ...story,
    flowBounds: translateRect(story.flowBounds, delta),
    inkBounds: translateRect(story.inkBounds, delta),
    ...(story.clipBounds ? {
      clipBounds: translateClipBounds ? translateRect(story.clipBounds, delta) : story.clipBounds,
    } : {}),
    blocks: story.blocks.map((block) => {
      if (block.kind === 'paragraph') return translateParagraphLayout(block, delta);
      if (block.kind === 'table') return translateTextBoxStoryTable(block, delta);
      throw new Error(`Text-box story contains unsupported retained node: ${block.kind}`);
    }),
  };
}


/**
 * Translation that keeps an aligned anchor's `wp:align` values when a fit
 * gives a text box a fitted extent different from its authored one
 * (ECMA-376 §20.4.2.2 wp:align / §20.4.3.2 ST_AlignV, §21.1.2.1.3 spAutoFit): the aligned edge
 * belongs to the drawn extent. A trailing value (`right`/`bottom`, or
 * `inside`/`outside` by page parity) keeps the fitted box's trailing edge on
 * the authored one and `center` keeps the centre. Offsets, percentages and
 * leading values keep the fitted box where acquisition placed it. Both frames
 * are in the same coordinate space, whose axes are the anchor's physical
 * positionH/positionV axes (the logical page, or the upright drawing frame of
 * a vertical section).
 */
export function alignedAutofitTranslation(
  input: Readonly<Pick<import('./anchor-input.js').AnchorAcquisitionInput, 'horizontal' | 'vertical'>>,
  pageParity: 'odd' | 'even' | null,
  authored: LayoutRect,
  fitted: LayoutRect,
): LayoutTranslation {
  const axisShift = (
    axis: 'horizontal' | 'vertical',
    authoredStart: number,
    authoredSize: number,
    fittedStart: number,
    fittedSize: number,
  ): number => {
    const choice = input[axis].choice;
    if (choice.kind !== 'align' || authoredSize === fittedSize) return 0;
    const placement = alignedAnchorPlacement(axis, choice.value, pageParity);
    const shift = placement === 'trailing'
      ? authoredStart + authoredSize - fittedStart - fittedSize
      : placement === 'center'
        ? authoredStart + authoredSize / 2 - fittedStart - fittedSize / 2
        : 0;
    return Number.isFinite(shift) ? shift : 0;
  };
  return {
    xPt: axisShift('horizontal', authored.xPt, authored.widthPt, fitted.xPt, fitted.widthPt),
    yPt: axisShift('vertical', authored.yPt, authored.heightPt, fitted.yPt, fitted.heightPt),
  };
}

type TextBoxShape = import('./types.js').DeepReadonly<ShapeRun & import('./types.js').VmlShapeAcquisitionFacts
  & import('./types.js').ShapeTextBodyAcquisitionFacts>;

/** What one pass of acquireShapeTextBoxLayout over an unwrapped body
 * (bodyPr wrap="none") found; written by the pass. */
type UnwrappedTextBoxPass = {
  /** The inset band width and the inline insets. */
  inlineBandPt: number;
  inlineInsetsPt: number;
  /** The inline extent [start, end] of every paragraph line box, from the
   * start of the inset band, in story order. */
  lines: (readonly [number, number])[];
  /** The widest band the parent container allows a line; +Infinity without
   * a container. */
  maximumBandPt: number;
  /** Whether a paragraph was broken at `maximumBandPt`. */
  brokenAtMaximum: boolean;
};

/** UnwrappedTextBoxPass.lines of `blocks`. Paragraph blocks only; a table
 * keeps its own width. */
function textBoxLineExtents(
  blocks: readonly import('./types.js').DeepReadonly<StoryLayout['blocks'][number]>[],
  bandStartPt: number,
): (readonly [number, number])[] {
  const extents: (readonly [number, number])[] = [];
  for (const block of blocks) {
    if (block.kind !== 'paragraph') continue;
    for (const line of block.lines) {
      extents.push([line.bounds.xPt - bandStartPt, line.bounds.xPt + line.bounds.widthPt - bandStartPt]);
    }
  }
  return extents;
}

/** Acquires a DrawingML/WPS text body through the same paragraph measurement
 * and retained layout seam used by ordinary WordprocessingML paragraphs. */
export function acquireShapeTextBoxLayout(
  shape: TextBoxShape,
  rect: LayoutRect,
  options: ShapeTextBoxAcquisitionOptions,
): TextBoxLayout | undefined {
  if (!shape.textUpright || Math.abs((shape.rotation ?? 0) % 180) !== 90) {
    return acquireShapeTextBoxLayoutInFrame(shape, rect, options);
  }
  // ECMA-376 §20.4.2.22 bodyPr@upright: the text does not turn with its shape.
  // Word sets it in the box that the quarter-turned shape covers on the page;
  // the shape keeps its own box.
  const layout = acquireShapeTextBoxLayoutInFrame(shape, quarterTurnedRect(rect), options);
  if (!layout) return undefined;
  const flowBounds = quarterTurnedRect(layout.flowBounds);
  return Object.freeze({ ...layout, flowBounds, inkBounds: flowBounds });
}

/** The box that `rect` covers after a quarter turn about its centre. */
function quarterTurnedRect(rect: import('./types.js').DeepReadonly<LayoutRect>): LayoutRect {
  const half = (rect.widthPt - rect.heightPt) / 2;
  return Object.freeze({
    xPt: rect.xPt + half, yPt: rect.yPt - half, widthPt: rect.heightPt, heightPt: rect.widthPt,
  });
}

function acquireShapeTextBoxLayoutInFrame(
  shape: TextBoxShape,
  rect: LayoutRect,
  options: ShapeTextBoxAcquisitionOptions,
): TextBoxLayout | undefined {
  const stackedWordArt = shape.textVert === 'wordArtVert' || shape.textVert === 'wordArtVertRtl';
  // ECMA-376 §21.1.2.1.1 bodyPr@wrap, §20.1.10.85 ST_TextWrappingType: `none`
  // keeps lines unbroken ("words spill out of the bounding rectangle"); an
  // absent or `square` wrap wraps at the inset rectangle. Stacked WordArt
  // keeps its measured unwrapped columns (issue #1668) unchanged.
  // vertOverflow `ellipsis` (§20.1.10.84: cut the text and mark the cut with
  // an ellipsis) is not implemented. A body that asks for it keeps the
  // wrapped layout and clip of a `square` body whatever its wrap, so that
  // nothing of it is laid out past a cut that has no mark.
  if (shape.textWrap !== 'none' || stackedWordArt || shape.textVertOverflow === 'ellipsis') {
    return acquireShapeTextBoxLayoutIn(shape, rect, options, null);
  }
  // WORD_UNWRAPPED_TEXT_BOX_PARENT_CONTAINER (horizontal) and
  // LIBRARY_UNWRAPPED_VERTICAL_TEXT_BOX_COLUMN_HEIGHT (vertical): a line
  // breaks only past the anchor's column extent along the line less the
  // box's inline insets. Each paragraph decides for itself
  // (ParagraphPlacement.noWrapMaximumWidthPt): one whose unbroken lines fit
  // that extent keeps the box's inset band, so a long paragraph does not move
  // the lines of a short one. WORD_UNWRAPPED_TEXT_BOX_EXTENT: the box takes
  // the inline extent of its widest line plus both inline insets, wider or
  // narrower than the stored one, and the container's extent when a paragraph
  // broke there; it keeps its start edge, and an aligned anchor re-aligns it
  // (alignedAutofitTranslation). A box outside that rule only grows, and only
  // under §21.1.2.1.4 spAutoFit.
  const vertical = retainedTextBoxVerticalMode(shape.textVert) !== undefined;
  const pass = (): UnwrappedTextBoxPass => ({
    inlineBandPt: 0, inlineInsetsPt: 0, lines: [],
    maximumBandPt: Number.POSITIVE_INFINITY, brokenAtMaximum: false,
  });
  // An inline drawing was fitted before its line was laid out
  // (fitInlineUnwrappedTextBoxes): its extent is settled, and this box, the
  // painted shape and the inline advance all take it.
  if (settledInlineTextBoxes.has(shape)) return acquireShapeTextBoxLayoutIn(shape, rect, options, pass());
  const inlineExtentOf = (of: LayoutRect) => vertical ? of.heightPt : of.widthPt;
  const layOut = (extentPt: number): UnwrappedTextBoxFit | undefined => {
    const found = pass();
    const layout = acquireShapeTextBoxLayoutIn(shape, vertical
      ? { ...rect, heightPt: extentPt }
      : { ...rect, widthPt: extentPt }, options, found);
    return layout ? { extentPt, layout, found } : undefined;
  };
  const authored = layOut(inlineExtentOf(rect));
  const takesTextExtent = unwrappedBoxTakesTextExtent(shape);
  if (!authored || (!takesTextExtent && shape.textAutofit !== 'sp')) return authored?.layout;
  // The box holds the band its lines need and both inline insets.
  // The band grows to the container's extent at most (a line that cannot
  // break there runs out of the fitted box), and that extent is where the
  // fit settles when a paragraph broke there. A box of the container's
  // extent has no room to grow, so fitting it leaves it as it is.
  if (authored.found.brokenAtMaximum) return (unwrappedTextBoxContainerFit(authored, layOut) ?? authored).layout;
  const base = (takesTextExtent ? unwrappedTextBoxShrunk(authored, layOut) : undefined) ?? authored;
  const fitted = unwrappedTextBoxFit(base, layOut);
  // A fitted extent is settled only when fitting it again returns it.
  if (fitted === base || (!fitted.found.brokenAtMaximum && unwrappedTextBoxFit(fitted, layOut) === fitted)) {
    return fitted.layout;
  }
  return (unwrappedTextBoxContainerFit(authored, layOut) ?? authored).layout;
}

type UnwrappedTextBoxFit = Readonly<{ extentPt: number; layout: TextBoxLayout; found: UnwrappedTextBoxPass }>;

/** Whether a shape's outline is its whole box: the rect preset, or the path
 * through the four corners that a VML text box writes. */
function outlineIsBox(shape: TextBoxShape): boolean {
  if (shape.presetGeometry) return shape.presetGeometry === 'rect';
  const corners = new Set<string>();
  for (const command of shape.subpaths.length === 1 ? shape.subpaths[0]! : []) {
    if (command.cmd === 'close') continue;
    if ((command.cmd !== 'moveTo' && command.cmd !== 'lineTo')
      || (command.x !== 0 && command.x !== 1) || (command.y !== 0 && command.y !== 1)) return false;
    corners.add(`${command.x} ${command.y}`);
  }
  return corners.size === 4;
}

/** WORD_UNWRAPPED_TEXT_BOX_EXTENT: whether an unwrapped box takes the extent
 * of its text whatever its autofit. Another outline than a rectangle, and a
 * vertical, turned or grouped box, is not measured. */
function unwrappedBoxTakesTextExtent(shape: TextBoxShape): boolean {
  return outlineIsBox(shape) && retainedTextBoxVerticalMode(shape.textVert) === undefined && !shape.rotation
    && !(shape as Partial<Pick<ParagraphShapeRun, 'anchorAcquisitionInput'>>).anchorAcquisitionInput?.group;
}

/** The box laid out at the extent of its widest line, or undefined when it is
 * no wider than that, or holds a table, a tab or no text. */
function unwrappedTextBoxShrunk(
  from: UnwrappedTextBoxFit,
  layOut: (extentPt: number) => UnwrappedTextBoxFit | undefined,
): UnwrappedTextBoxFit | undefined {
  const linePt = from.found.lines.reduce((widest, [startPt, endPt]) => Math.max(widest, endPt - startPt), 0);
  const extentPt = linePt + from.found.inlineInsetsPt;
  if (linePt <= UNWRAPPED_FIT_TOLERANCE_PT || extentPt >= from.extentPt - UNWRAPPED_FIT_TOLERANCE_PT
    || from.layout.story.blocks.some((block) => block.kind !== 'paragraph'
      || block.lines.some((line) => line.placements.some((placement) => placement.kind === 'tab')))) return undefined;
  return layOut(extentPt);
}

/** The layout of the box at its container's extent, or undefined when it has
 * no container or already reaches that extent. */
function unwrappedTextBoxContainerFit(
  from: UnwrappedTextBoxFit,
  layOut: (extentPt: number) => UnwrappedTextBoxFit | undefined,
): UnwrappedTextBoxFit | undefined {
  const extentPt = from.found.maximumBandPt + from.found.inlineInsetsPt;
  return Number.isFinite(extentPt) && extentPt > from.extentPt + UNWRAPPED_FIT_TOLERANCE_PT ? layOut(extentPt) : undefined;
}

/** How far each line of a fit runs past the start and the end of its band. */
function unwrappedTextBoxOverhangs(fit: UnwrappedTextBoxFit): (readonly [number, number])[] {
  return fit.found.lines.map(([startPt, endPt]) => [
    Math.max(0, -startPt), Math.max(0, endPt - fit.found.inlineBandPt),
  ] as const);
}

/** The inline extent of an unwrapped text box laid out as
 * `base`: one of the layouts it laid out, `base` included. In order:
 * 1. the smallest extent tried, from `base` up, whose layout holds every
 *    line in its band;
 * 2. the smallest extent tried whose layout holds every line but for an
 *    overhang no extent removes: a line of unchanged width that an indent
 *    keeps outside the edge it is aligned to;
 * 3. the container's extent, where the paragraph breaks or, when it cannot,
 *    runs out of the box; `base` without a container.
 * Growth moves the end edge only. How far a line's two edges follow it
 * depends on its alignment, indents and tabs, so that is measured: from
 * `base` and the latest grown layout, the growth that brings every line in
 * is solved for and laid out; when that asks for no more while a line growth
 * moves is still outside (a tab changed its width), the box grows by what is
 * outside. At most UNWRAPPED_FIT_EXTRA_LAYOUTS layouts are tried, and one
 * more at the container's extent. Every returned layout was laid out and
 * tested, never extrapolated. */
function unwrappedTextBoxFit(
  base: UnwrappedTextBoxFit,
  layOut: (extentPt: number) => UnwrappedTextBoxFit | undefined,
): UnwrappedTextBoxFit {
  const EPS = UNWRAPPED_FIT_TOLERANCE_PT;
  const overhangs = unwrappedTextBoxOverhangs(base);
  const outside = (fit: UnwrappedTextBoxFit, fixedStart?: readonly boolean[], fixedEnd?: readonly boolean[]) =>
    unwrappedTextBoxOverhangs(fit).reduce((most, [start, end], index) => Math.max(
      most, (fixedStart?.[index] ? 0 : start) + (fixedEnd?.[index] ? 0 : end)), 0);
  const maximumGrowthPt = Math.max(0, base.found.maximumBandPt - base.found.inlineBandPt);
  // The first trial holds every line whichever way it is aligned.
  let growthPt = Math.min(maximumGrowthPt, outside(base));
  if (growthPt <= EPS) return base;
  const tried: UnwrappedTextBoxFit[] = [base];
  // Lines whose start (end) overhang growth does not reduce.
  let fixedStart: boolean[] = [];
  let fixedEnd: boolean[] = [];
  for (let extra = 0; extra < UNWRAPPED_FIT_EXTRA_LAYOUTS; extra += 1) {
    const extentPt = base.found.inlineBandPt + growthPt + base.found.inlineInsetsPt;
    if (extentPt <= base.extentPt + EPS || tried.some((fit) => Math.abs(fit.extentPt - extentPt) <= EPS)) break;
    const latest = layOut(extentPt);
    if (!latest || latest.found.lines.length !== overhangs.length || latest.found.brokenAtMaximum) break;
    const actualGrowthPt = latest.found.inlineBandPt - base.found.inlineBandPt;
    if (actualGrowthPt <= EPS) break;
    tried.push(latest);
    if (outside(latest) <= EPS) break;
    let neededPt = 0;
    fixedStart = [];
    fixedEnd = [];
    overhangs.forEach(([start, end], index) => {
      const startShare = (latest.found.lines[index]![0] - base.found.lines[index]![0]) / actualGrowthPt;
      const endShare = (latest.found.lines[index]![1] - base.found.lines[index]![1]) / actualGrowthPt;
      // A line growth widens (a tab follows the band) is not held outside by
      // an indent: no extent tried holds it.
      const sameWidth = Math.abs(endShare - startShare) * actualGrowthPt <= EPS;
      fixedStart.push(sameWidth && startShare <= 1e-3);
      fixedEnd.push(sameWidth && endShare >= 1 - 1e-3);
      if (startShare > 1e-3) neededPt = Math.max(neededPt, start / startShare);
      if (endShare < 1 - 1e-3) neededPt = Math.max(neededPt, end / (1 - endShare));
    });
    const movable = outside(latest, fixedStart, fixedEnd);
    growthPt = Math.min(maximumGrowthPt,
      movable > EPS && neededPt <= actualGrowthPt + EPS ? actualGrowthPt + movable : neededPt);
    if (growthPt <= EPS) break;
  }
  const smallest = (fits: readonly UnwrappedTextBoxFit[]) => [...fits].sort((a, b) => a.extentPt - b.extentPt)[0];
  const holding = smallest(tried.filter((fit) => outside(fit) <= EPS))
    ?? smallest(tried.filter((fit) => outside(fit, fixedStart, fixedEnd) <= EPS));
  if (holding) return holding;
  return tried.find((fit) => Math.abs(fit.found.inlineBandPt - base.found.maximumBandPt) <= EPS)
    ?? unwrappedTextBoxContainerFit(base, layOut) ?? base;
}

/** Lengths closer than this are one length to the unwrapped text-box fit. */
const UNWRAPPED_FIT_TOLERANCE_PT = 1e-4;

/** The most grown layouts one fit of an unwrapped spAutoFit text box tries
 * before it settles on one of them or on the container's extent. The fit
 * runs once more from the extent it found, to confirm it. */
const UNWRAPPED_FIT_EXTRA_LAYOUTS = 3;

/** Inline shape runs whose text box fitInlineUnwrappedTextBoxes fitted. */
const settledInlineTextBoxes = new WeakSet<object>();

/** Whether a shape is an unwrapped text box whose fitted extent
 * (acquireShapeTextBoxLayout) an inline drawing must take before its line is
 * laid out (fitInlineUnwrappedTextBoxes). */
function fittedUnwrappedTextBox(run: ParagraphAcquisitionInput['runs'][number]): boolean {
  return run.type === 'shape' && run.inline === true && run.textWrap === 'none'
    && (run as import('./types.js').ShapeTextBodyAcquisitionFacts).textVertOverflow !== 'ellipsis'
    && (run.textAutofit === 'sp' || unwrappedBoxTakesTextExtent(run))
    && run.textVert !== 'wordArtVert' && run.textVert !== 'wordArtVertRtl'
    && (run.textBoxInput?.kind === 'complete' ? run.textBoxInput.blockCount > 0
      : (run.textBoxInput?.paragraphs.length ?? run.textBlocks?.length ?? 0) > 0);
}

type FittedInlineExtent = Readonly<{ widthPt: number; heightPt: number }> | null;
/** Fitted extents per paragraph acquisition cache (one layout session: its
 * keys hold that session's object ordinals), source paragraph and
 * acquisition key of the inputs that reach the text-box measurement;
 * bounded per paragraph. */
const fittedInlineTextBoxExtents = new WeakMap<ParagraphAcquisitionRuntimeCache,
  WeakMap<ParagraphAcquisitionInput, Map<string, readonly FittedInlineExtent[]>>>();
/** One projected paragraph per source paragraph and fitted extents, so equal
 * fits keep one identity for the paragraph acquisition cache. */
const fittedInlineTextBoxProjections = new WeakMap<ParagraphAcquisitionInput, Map<string, ParagraphAcquisitionInput>>();
const FITTED_INLINE_EXTENT_KEYS_PER_PARAGRAPH = 64;

/** ECMA-376 §21.1.2.1.4: an inline drawing (wp:inline) whose text box is
 * unwrapped and fitted is resized to contain its text before the line
 * that holds it is laid out, so the line reserves, and the drawing paints,
 * the fitted extent (a wrapped spAutoFit inline box keeps its authored
 * extent as before). The fit is keyed by the paragraph acquisition key with
 * the paragraph's own position left out (paragraphAcquisitionKey: the
 * context, measurer, environment facts, anchor frames and complete-story
 * acquirer a nested text box reads), so equivalent acquisitions, which
 * allocate fresh environments, fit once; and the projected paragraph is
 * shared by every acquisition with the same fitted extents. */
function fitInlineUnwrappedTextBoxes(
  paragraph: ParagraphAcquisitionInput,
  options: ParagraphAcquisitionOptions,
): ParagraphAcquisitionInput {
  if (!paragraph.runs.some(fittedUnwrappedTextBox)) return paragraph;
  const column = options.anchorFrames?.column;
  const cache = options.environment.layoutServices
    ? paragraphAcquisitionCacheOf(options.environment.layoutServices)
    : undefined;
  const fitKey = cache ? paragraphAcquisitionKey(cache, paragraph, {
    ...options,
    placement: {
      ...options.placement, startYPt: 0, maximumYPt: 0, suppressSpaceBefore: false, wrap: undefined,
    },
  }) : undefined;
  let byParagraph = cache ? fittedInlineTextBoxExtents.get(cache) : undefined;
  if (cache && !byParagraph) fittedInlineTextBoxExtents.set(cache, byParagraph = new WeakMap());
  let byKey = byParagraph?.get(paragraph);
  let extents = fitKey === undefined ? undefined : byKey?.get(fitKey);
  if (!extents) {
    extents = paragraph.runs.map((run, runIndex): FittedInlineExtent => {
      if (!fittedUnwrappedTextBox(run) || run.type !== 'shape') return null;
      const box = acquireShapeTextBoxLayout(run, { xPt: 0, yPt: 0, widthPt: run.widthPt, heightPt: run.heightPt }, {
        id: `${options.id}:textbox-fit:${runIndex}`,
        source: runSource(options.source, runIndex),
        flowDomainId: options.flowDomainId,
        context: options.context,
        measurer: options.measurer,
        environment: options.environment,
        input: run.textBoxInput,
        acquireCompleteStory: options.acquireCompleteStory,
        ...(column ? { parentContainer: column } : {}),
      });
      // Every fitted run takes the extent of the box laid out here, changed
      // or not: the retained box is laid out in it and is not fitted again.
      return box ? { widthPt: box.flowBounds.widthPt, heightPt: box.flowBounds.heightPt } : null;
    });
    if (fitKey !== undefined) {
      if (!byKey) byParagraph!.set(paragraph, byKey = new Map());
      if (byKey.size >= FITTED_INLINE_EXTENT_KEYS_PER_PARAGRAPH) byKey.clear();
      byKey.set(fitKey, extents);
    }
  }
  if (extents.every((extent) => extent === null)) return paragraph;
  const projectionKey = JSON.stringify(extents);
  let projections = fittedInlineTextBoxProjections.get(paragraph);
  if (!projections) fittedInlineTextBoxProjections.set(paragraph, projections = new Map());
  const projected = projections.get(projectionKey);
  if (projected) return projected;
  const fitted = Object.freeze({
    ...paragraph,
    runs: Object.freeze(paragraph.runs.map((run, runIndex) => {
      const extent = extents[runIndex];
      if (!extent) return run;
      const settled = Object.freeze({ ...run, ...extent });
      settledInlineTextBoxes.add(settled);
      return settled;
    })),
  }) as ParagraphAcquisitionInput;
  if (projections.size >= FITTED_INLINE_EXTENT_KEYS_PER_PARAGRAPH) projections.clear();
  projections.set(projectionKey, fitted);
  return fitted;
}

function acquireShapeTextBoxLayoutIn(
  shape: TextBoxShape,
  rect: LayoutRect,
  options: ShapeTextBoxAcquisitionOptions,
  unwrapped: UnwrappedTextBoxPass | null,
): TextBoxLayout | undefined {
  const source = options.source;
  const acquisition: TextBoxAcquisitionInput = options.input ?? {
    kind: 'compatibility',
    source: {
      story: 'textbox',
      storyInstance: `${source.story}:${source.storyInstance}:${source.path.join('.')}`,
      path: [],
    },
    paragraphs: normalizeTextBoxInput(shape, {
      story: 'textbox',
      storyInstance: `${source.story}:${source.storyInstance}:${source.path.join('.')}`,
      path: [],
    }),
  };
  const storySource = acquisition.source;
  const blockCount = acquisition.kind === 'complete'
    ? acquisition.blockCount
    : acquisition.paragraphs.length;
  if (blockCount === 0) return undefined;
  // Part 4 §19.1.2.14: text layout uses the envelope of the retained
  // rectangles; their union clips ink. Keep the host frame/pivot unchanged.
  const regions = shape.vmlTextRects;
  let textRect: [number, number, number, number] | undefined;
  for (const region of regions ?? []) {
    textRect = textRect ? [
      Math.min(textRect[0], region[0]), Math.min(textRect[1], region[1]),
      Math.max(textRect[2], region[2]), Math.max(textRect[3], region[3]),
    ] : [region[0], region[1], region[2], region[3]];
  }
  const stackedWordArt = shape.textVert === 'wordArtVert' || shape.textVert === 'wordArtVertRtl';
  const verticalMode = retainedTextBoxVerticalMode(shape.textVert);
  // The vert2 line-box controls cover vert/vert270/eaVert/mongolianVert.
  // Stacked WordArt (§20.1.10.83) uses the turned frame for projection.
  const verticalFrameLines = !verticalMode || stackedWordArt ? undefined
    : verticalMode === 'eaVert' || verticalMode === 'mongolianVert' ? 'upright' : 'rotated';
  const paragraphEnvironment: ParagraphMeasurementEnvironment = verticalMode
    ? {
        ...options.environment,
        nonHorizontalContainerFlow: true,
        verticalFrameLines,
      }
    : options.environment;
  const contentBounds: LayoutRect = verticalMode ? {
    xPt: -rect.heightPt / 2,
    yPt: -rect.widthPt / 2,
    widthPt: rect.heightPt,
    heightPt: rect.widthPt,
  } : rect;
  const normalized = acquisition.kind === 'compatibility'
    ? acquisition.paragraphs
    : Object.freeze([]);
  // lIns/tIns/rIns/bIns are physical shape edges (WORD_TEXT_BOX_PHYSICAL_INSETS);
  // the story frame below is the rotated logical frame (x along the line,
  // y along the block axis), so each inset moves to the logical edge that
  // its physical edge becomes. A clockwise frame (vert, eaVert and the
  // WordArt projection) maps inline start/end to physical top/bottom and
  // block start/end to physical right/left; the WordArt LTR-column projection
  // below then mirrors the block axis without swapping these insets. vert270
  // runs inline start/end from physical bottom to top, block from left.
  // WORD_TEXT_BOX_PHYSICAL_INSETS: a DrawingML text body's insets start at the
  // inner edge of the outline, painted or not; a legacy v:textbox keeps the
  // bare insets.
  const outlineHalfPt = shape.vmlTextBox ? 0 : Math.max(0, shape.strokeWidth ?? 0) / 2;
  const physicalInsets = {
    topPt: (shape.textInsetT ?? 0) + outlineHalfPt, rightPt: (shape.textInsetR ?? 0) + outlineHalfPt,
    bottomPt: (shape.textInsetB ?? 0) + outlineHalfPt, leftPt: (shape.textInsetL ?? 0) + outlineHalfPt,
  };
  // ECMA-376 §20.1.9.22: the insets apply within the text rectangle of the
  // preset, flipped with its outline (§20.1.7.6). WORD_FLIPPED_SHAPE_TEXT then
  // turns the whole frame. An unwrapped body was measured in rectangles only
  // and keeps the box.
  const presetRect = shape.vmlTextBox || !shape.presetGeometry || unwrapped ? null
    : getPresetTextRect(shape.presetGeometry, rect.widthPt, rect.heightPt, [...(shape.adjValues ?? [])]);
  if (presetRect) {
    const [left, top, right, bottom] = presetRect;
    physicalInsets.leftPt += shape.flipH ? rect.widthPt - right : left;
    physicalInsets.rightPt += shape.flipH ? left : rect.widthPt - right;
    physicalInsets.topPt += shape.flipV ? rect.heightPt - bottom : top;
    physicalInsets.bottomPt += shape.flipV ? top : rect.heightPt - bottom;
  }
  const insets = textBoxLogicalInsets(physicalInsets, stackedWordArt ? 'vert' : verticalMode);
  if (textRect) {
    insets.leftPt += textRect[0]*contentBounds.widthPt;
    insets.topPt += textRect[1]*contentBounds.heightPt;
    insets.rightPt += (1-textRect[2])*contentBounds.widthPt;
    insets.bottomPt += (1-textRect[3])*contentBounds.heightPt;
  }
  const innerBounds = {
    xPt: contentBounds.xPt + insets.leftPt,
    yPt: contentBounds.yPt + insets.topPt,
    widthPt: Math.max(0, contentBounds.widthPt - insets.leftPt - insets.rightPt),
    heightPt: Math.max(0, contentBounds.heightPt - insets.topPt - insets.bottomPt),
  };
  // An unwrapped paragraph breaks only at the extent its parent container
  // allows a line (acquireShapeTextBoxLayout).
  const unwrappedPlacement = !unwrapped ? undefined : (() => {
    unwrapped.inlineBandPt = innerBounds.widthPt;
    unwrapped.inlineInsetsPt = insets.leftPt + insets.rightPt;
    if (!options.parentContainer) return { noWrap: true as const };
    unwrapped.maximumBandPt = verticalMode
      ? libraryUnwrappedVerticalTextBoxMaximumBandPt(options.parentContainer.heightPt, unwrapped.inlineInsetsPt)
      : wordUnwrappedTextBoxMaximumBandPt(options.parentContainer.widthPt, unwrapped.inlineInsetsPt);
    return { noWrap: true as const, noWrapMaximumWidthPt: unwrapped.maximumBandPt };
  })();
  // A paragraph broken at the container's extent is set in a band of it.
  const brokenAtMaximum = (blocks: readonly import('./types.js').DeepReadonly<StoryLayout['blocks'][number]>[]) =>
    !!unwrapped && Math.abs(unwrapped.maximumBandPt - innerBounds.widthPt) > 1e-6
    && blocks.some((block) => block.kind === 'paragraph'
      && Math.abs(block.flowBounds.widthPt - unwrapped.maximumBandPt) <= 1e-6);
  const acquireCompleteStory = options.acquireCompleteStory;
  if (acquisition.kind === 'complete' && !acquireCompleteStory) {
    throw new Error('Complete text-box content requires the shared story acquisition adapter');
  }
  const acquireStory = (pageFrames?: StoryPageFrames): StoryLayout => acquireCompleteStory!({
    source: storySource,
    container: {
      id: `${options.id}:story`,
      kind: 'textbox',
      bounds: innerBounds,
      ...(stackedWordArt ? { quarterTurnMath: true } : {}),
      ...(verticalMode ? { quarterTurned: true } : {}),
      // Inside a turned host (a rotated text box or cell), or turned itself
      // by its shape rotation, a horizontal box's lines are turned: its ruby
      // guide stays as it was (WORD_RUBY_ALIGN_PLACEMENT is unmeasured there).
      ...(!verticalMode && (options.environment.nonHorizontalContainerFlow === true
        || options.environment.withinRotatedFrame === true
        || options.environment.verticalFrameLines !== undefined
        || options.environment.verticalCJK === true
        || (options.environment.pageWritingMode !== undefined
          && options.environment.pageWritingMode !== 'horizontal-tb')
        || (!shape.textUpright && (shape.rotation ?? 0) % 360 !== 0)
        || (stackedWordArt && shape.flipV))
        ? { withinRotatedFrame: true } : {}),
      ...(verticalFrameLines ? { verticalFrameLines } : {}),
      capacity: 'unbounded',
      ...(stackedWordArt && shape.textWrap === 'none' ? { noWrap: true } : unwrappedPlacement),
    },
    coordinateSpace: options.coordinateSpace ?? 'section-logical',
    ...(pageFrames ? { pageFrames } : {}),
  });
  let yPt = contentBounds.yPt + insets.topPt;
  let previousInput: NormalizedTextBoxParagraphInput | null = null;
  const paragraphs = normalized.map((input, blockIndex) => {
    const textRuns: DocRun[] = input.runs.map((run) => shapeRunToDocRun({
      text: run.text,
      fontSizePt: run.fontSizePt,
      color: run.color?.slice(1) ?? null,
      fontFamily: run.fontFamily ?? null,
      fontFamilyEastAsia: run.fontFamilyEastAsia ?? null,
      bold: run.bold,
      italic: run.italic,
      rtl: run.rtl,
      cs: run.cs,
      fontFamilyCs: run.fontFamilyCs,
      fontSizeCsPt: run.fontSizeCsPt,
      boldCs: run.boldCs,
      italicCs: run.italicCs,
      ruby: run.ruby,
    }, shape.textVert));
    const availableImageWidthPt = Math.max(
      0,
      contentBounds.widthPt - insets.leftPt - insets.rightPt
        - input.indentLeftPt - input.indentRightPt - Math.max(0, input.indentFirstPt),
    );
    const imageNaturalWidthPt = verticalMode
      ? input.image?.heightPt ?? 0 : input.image?.widthPt ?? 0;
    const imageNaturalHeightPt = verticalMode
      ? input.image?.widthPt ?? 0 : input.image?.heightPt ?? 0;
    const imageScale = imageNaturalWidthPt > availableImageWidthPt && imageNaturalWidthPt > 0
      ? availableImageWidthPt / imageNaturalWidthPt
      : 1;
    const runs: DocRun[] = input.image ? [{
      type: 'image', imagePath: input.image.imagePath, mimeType: input.image.mimeType,
      ...(input.image.svgImagePath ? { svgImagePath: input.image.svgImagePath } : {}),
      widthPt: imageNaturalWidthPt > 0 ? imageNaturalWidthPt * imageScale : availableImageWidthPt,
      heightPt: imageNaturalHeightPt > 0
        ? imageNaturalHeightPt * imageScale : availableImageWidthPt,
      anchor: false,
    } as DocRun] : textRuns;
    const paragraph: ParagraphAcquisitionInput = {
      alignment: input.alignment,
      indentLeft: input.indentLeftPt,
      indentRight: input.indentRightPt,
      indentFirst: input.indentFirstPt,
      spaceBefore: input.spacing.beforePt,
      spaceAfter: input.spacing.afterPt,
      lineSpacing: input.lineSpacing,
      numbering: input.numbering ?? null,
      numberingMarkerShapeInput: input.numberingMarkerShapeInput,
      tabStops: [...input.tabStops],
      bidi: input.bidi,
      contextualSpacing: input.contextualSpacing,
      styleId: input.styleId,
      runs: runs as ParagraphAcquisitionInput['runs'],
    };
    const context = textBoxParagraphContext(options.context, paragraph);
    const gapPt = paragraphGapPt(
      previousInput,
      input,
      previousInput?.spacing.afterPt ?? 0,
      input.spacing.beforePt,
      paragraphGapFoldOf(compatOf(options.environment)),
    );
    yPt += gapPt;
    const child = acquireParagraphLayout(paragraph, {
      id: `${options.id}:paragraph:${blockIndex}`,
      source: input.source,
      flowDomainId: `${options.flowDomainId}:textbox`,
      ordinaryFlow: true,
      context,
      placement: {
        startYPt: yPt,
        paragraphXPt: contentBounds.xPt + insets.leftPt,
        availableWidthPt: innerBounds.widthPt,
        maximumYPt: contentBounds.yPt + contentBounds.heightPt - insets.bottomPt,
        clearStopYPt: contentBounds.yPt + contentBounds.heightPt - insets.bottomPt,
        // The shared flow fold above owns the complete inter-paragraph gap.
        // Paragraph acquisition therefore starts at the resolved content edge.
        suppressSpaceBefore: true,
        ...(stackedWordArt && shape.textWrap === 'none' ? { noWrap: true } : unwrappedPlacement),
      },
      measurer: options.measurer,
      environment: paragraphEnvironment,
      exclusions: [],
    });
    yPt += child.advancePt - child.spacing.afterPt;
    previousInput = input;
    if (unwrapped) {
      unwrapped.lines.push(...textBoxLineExtents([child], innerBounds.xPt));
      if (brokenAtMaximum([child])) unwrapped.brokenAtMaximum = true;
    }
    return verticalMode ? orientVerticalTextBoxParagraph(child, verticalMode, innerBounds, insets, stackedWordArt) : child;
  });
  // An unwrapped body overflows its box unless bodyPr says otherwise
  // (§21.1.2.1.1 horzOverflow and vertOverflow, `overflow` when absent;
  // §21.1.2.1.2 gives wrap="none" with noAutofit as text extending outside the
  // box). WORD_TEXT_BOX_CONTENT_CLIP was measured on wrapped bodies only, so
  // it is not applied here. horzOverflow `clip` (§20.1.10.69) and
  // vertOverflow `clip` (§20.1.10.84) stop the text at the inset rectangle
  // along their physical axis, which a vertical body's logical frame swaps.
  // vertOverflow `ellipsis` (§20.1.10.84: cut the text and mark the cut with
  // an ellipsis) is not implemented: it neither clips nor marks, so no text
  // is hidden without the mark that says so.
  // ST_TextHorzOverflowType has no `ellipsis`.
  const unwrappedClip = (inner: LayoutRect): { clipBounds?: LayoutRect } => {
    const horizontal = shape.textHorzOverflow === 'clip';
    const vertical = shape.textVertOverflow === 'clip';
    const clipX = verticalMode ? vertical : horizontal;
    const clipY = verticalMode ? horizontal : vertical;
    if (!clipX && !clipY) return {};
    // An unclipped axis keeps a span no text box reaches.
    const OPEN_PT = 1e6;
    return {
      clipBounds: {
        xPt: clipX ? inner.xPt : inner.xPt - OPEN_PT,
        yPt: clipY ? inner.yPt : inner.yPt - OPEN_PT,
        widthPt: clipX ? inner.widthPt : inner.widthPt + 2 * OPEN_PT,
        heightPt: clipY ? inner.heightPt : inner.heightPt + 2 * OPEN_PT,
      },
    };
  };
  // The box composed around its story: autofit extent, anchor offset and
  // orientation. `storyToBox` carries story coordinates to the coordinates of
  // `rect`, the frame the caller places the box in.
  const compose = (completeStory: StoryLayout | undefined): Readonly<{
    layout: TextBoxLayout;
    storyToBox: Matrix2DData;
    storyFlowPt: Readonly<{ xPt: number; yPt: number }>;
  }> => {
    const fittedExtentPt = completeStory
      ? Math.max(0, completeStory.advancePt + insets.topPt + insets.bottomPt)
      : Math.max(0, yPt - contentBounds.yPt + insets.bottomPt);
    const mayAutofit = shape.textAutofit === 'sp' && blockCount > 0
      && (!verticalMode || normalized.every((input) => input.image === undefined));
    const effectiveRect = mayAutofit && Number.isFinite(fittedExtentPt) && fittedExtentPt > 0
      ? verticalMode
        ? { ...rect, widthPt: fittedExtentPt }
        : { ...rect, heightPt: fittedExtentPt }
      : rect;
    const effectiveContentBounds: LayoutRect = verticalMode ? {
      xPt: -effectiveRect.heightPt / 2,
      yPt: -effectiveRect.widthPt / 2,
      widthPt: effectiveRect.heightPt,
      heightPt: effectiveRect.widthPt,
    } : effectiveRect;
    const fittedParagraphs = verticalMode && effectiveRect.widthPt !== rect.widthPt
      && verticalMode !== 'mongolianVert'
      ? paragraphs.map((paragraph) => translateParagraphY(
          paragraph,
          effectiveContentBounds.yPt - contentBounds.yPt,
        ))
      : paragraphs;
    const effectiveInnerBounds = {
      xPt: effectiveContentBounds.xPt + insets.leftPt,
      yPt: effectiveContentBounds.yPt + insets.topPt,
      widthPt: Math.max(
        0,
        effectiveContentBounds.widthPt - insets.leftPt - insets.rightPt,
      ),
      heightPt: Math.max(
        0,
        effectiveContentBounds.heightPt - insets.topPt - insets.bottomPt,
      ),
    };
    const paragraphFlowBounds = unionLayoutRects(fittedParagraphs.map((paragraph) => paragraph.flowBounds))
      ?? { xPt: effectiveInnerBounds.xPt, yPt: effectiveInnerBounds.yPt, widthPt: 0, heightPt: 0 };
    const paragraphInkBounds = unionLayoutRects(fittedParagraphs.map((paragraph) => paragraph.inkBounds))
      ?? { xPt: effectiveInnerBounds.xPt, yPt: effectiveInnerBounds.yPt, widthPt: 0, heightPt: 0 };
    let story: StoryLayout = completeStory ?? {
      story: 'textbox',
      flowBounds: paragraphFlowBounds,
      inkBounds: paragraphInkBounds,
      clipBounds: effectiveInnerBounds,
      blocks: fittedParagraphs,
      advancePt: Math.max(0, fittedExtentPt - insets.topPt - insets.bottomPt),
      diagnostics: [],
    };
    // `story` is still in its logical block-axis frame here. Vertical text-box
    // orientation may mirror glyph/line geometry, but `anchor` is defined against
    // this pre-orientation text-body extent. Retain the scalar now so the later
    // physical projection cannot change vertical anchoring semantics.
    const anchorStoryExtentPt = wordTextBoxVisibleAnchorExtentPt(story);
    if (unwrapped && completeStory) {
      unwrapped.lines = textBoxLineExtents(completeStory.blocks, innerBounds.xPt);
      unwrapped.brokenAtMaximum = brokenAtMaximum(completeStory.blocks);
    }
    const fittedShiftPt = completeStory && verticalMode
      ? effectiveContentBounds.yPt - contentBounds.yPt
      : 0;
    if (completeStory && verticalMode) {
      story = orientVerticalTextBoxStory(
        translateTextBoxStory(story, fittedShiftPt),
        verticalMode,
        effectiveInnerBounds,
        insets,
        stackedWordArt,
      );
    }
    // WordArt columns advance rightwards: anchoring shifts the mirrored local
    // block axis negatively so ctr/b move toward the physical trailing edge.
    const anchorShiftPt = (stackedWordArt ? -1 : 1) * textBoxAnchorOffsetPt(
      shape.textAnchor,
      effectiveInnerBounds.heightPt,
      anchorStoryExtentPt,
    );
    story = translateTextBoxStory(story, anchorShiftPt, false);
    // Issue #1668 Word controls: 0/30/90 degree shape rotations carry the
    // WordArt text frame; flipH keeps it readable, flipV turns it 180 degrees.
    // Retain the composed transform here so paint/indexing use the same frame.
    // ECMA-376 §20.4.2.22 bodyPr@upright opts out of the accompanying
    // shape transform, including WordArt's vertical-flip rotation.
    const textRotationDeg = shape.textUpright ? 0
      : (shape.rotation ?? 0) + (turnsTextUpsideDown(shape) ? 180 : 0);
    // Exact data for quarter turns: Math.cos(π/2) is not 0, and a quarter
    // turn must stay one (axis-aligned) for its story's page frames.
    const quarterTurns = Number.isInteger(textRotationDeg / 90)
      ? (((textRotationDeg / 90) % 4) + 4) % 4
      : null;
    const sin = quarterTurns === null
      ? Math.sin(textRotationDeg * Math.PI / 180) : [0, 1, 0, -1][quarterTurns]!;
    const cos = quarterTurns === null
      ? Math.cos(textRotationDeg * Math.PI / 180) : [1, 0, -1, 0][quarterTurns]!;
    const orientation: Matrix2DData = verticalMode ? {
      a: 0,
      b: verticalMode === 'vert270' ? -1 : 1,
      c: verticalMode === 'vert270' ? 1 : -1,
      d: 0,
      e: effectiveRect.xPt + effectiveRect.widthPt / 2,
      f: effectiveRect.yPt + effectiveRect.heightPt / 2,
    } : { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 };
    // DrawingML text follows its shape rotation unless bodyPr@upright opts out.
    // Compose once here so canvas paint and the text index share the same frame.
    const centerX = effectiveRect.xPt + effectiveRect.widthPt / 2;
    const centerY = effectiveRect.yPt + effectiveRect.heightPt / 2;
    const transform = textRotationDeg === 0 ? orientation : composeAffine({
      a: cos, b: sin, c: -sin, d: cos,
      e: centerX - cos * centerX + sin * centerY,
      f: centerY - sin * centerX - cos * centerY,
    }, orientation);
    const layout: TextBoxLayout = deepFreezePlainData({
      kind: 'textbox', id: options.id, source: normalized[0]?.source ?? storySource,
      flowDomainId: `${options.flowDomainId}:textbox`, flowBounds: effectiveRect, inkBounds: effectiveRect,
      ...(shape.defaultTextColor ? {
        defaultTextColor: `#${shape.defaultTextColor.replace(/^#/u, '')}`,
      } : {}),
      // Word issue #1668 controls retain overflow in fixed stacked WordArt
      // boxes (wrap square/none and multi-paragraph cases); do not add a body clip.
      ...(unwrapped ? unwrappedClip(effectiveInnerBounds) : {
        ...((shape.vmlTextRects?.length || shape.textAutofit === 'none') && !stackedWordArt ? {
          clipBounds: !verticalMode && !shape.vmlTextRects?.length
            ? wordTextBoxContentClipBounds(effectiveContentBounds, effectiveInnerBounds)
            : effectiveInnerBounds,
        } : {}),
      }),
      ...(regions?.length && !unwrapped ? { clipRects: regions.map(r => ({
        xPt: effectiveContentBounds.xPt+r[0]*effectiveContentBounds.widthPt,
        yPt: effectiveContentBounds.yPt+r[1]*effectiveContentBounds.heightPt,
        widthPt: (r[2]-r[0])*effectiveContentBounds.widthPt,
        heightPt: (r[3]-r[1])*effectiveContentBounds.heightPt,
      })) } : {}),
      advancePt: 0, ordinaryFlow: false, story,
      transform,
      writingMode: shape.textVert === 'vert270' ? 'vertical-lr' : shape.textVert ? 'vertical-rl' : 'horizontal-tb',
      insets,
      contentBounds: effectiveContentBounds,
      ...(verticalMode ? { verticalMode } : {}),
    });
    return {
      layout,
      storyToBox: composeAffine(transform, translationAffine(0, fittedShiftPt + anchorShiftPt)),
      storyFlowPt: { xPt: 0, yPt: fittedShiftPt + anchorShiftPt },
    };
  };
  if (acquisition.kind !== 'complete') return compose(undefined).layout;
  const boxPageFrames = options.pageFrames;
  if (!boxPageFrames) return compose(acquireStory()).layout;
  // Page frames of the story's page-placed content (story-page-frames.ts):
  // carried into story coordinates through the box's own story placement,
  // which depends on the story's extent (autofit, anchor offset), which can
  // depend on that content as placed. Solved for frames the story was laid
  // out with that are exactly the ones its placement implies
  // (solveStoryPageFrames); the limit only guards resources. A story without
  // such content depends on no frames.
  const framesFor = (composed: ReturnType<typeof compose>): StoryPageFrames | null => {
    const frames = storyPageFramesThrough(boxPageFrames, composed.storyToBox);
    return frames && Object.freeze({ ...frames, storyFlowPt: composed.storyFlowPt });
  };
  const seed = compose(acquireStory());
  if (!seed.layout.story.bandDependent) return seed.layout;
  const start = framesFor(seed);
  if (!start) return seed.layout;
  try {
    return solveStoryPageFrames(start, (frames) => {
      const composed = compose(frames ? acquireStory(frames) : acquireStory());
      return { value: composed.layout, next: framesFor(composed) };
    }, 16);
  } catch (error) {
    if (error instanceof ExactConvergenceError) {
      throw new LayoutInvariantError(
        'NON_CONVERGENCE',
        `text-box story page frames did not converge (${error.reason}; ${error.states.length} states)`,
      );
    }
    throw error;
  }
}

/**
 * How the anchor reflow of a paragraph ends (acquireParagraphResult), and
 * how the move of a wrapped drawing below upright block tables
 * (`word-vertical-section-upright-block-table`) is resolved with it. Library
 * solver policy for the body paragraphs of a section that lays block tables
 * out upright (ParagraphAcquisitionOptions.uprightTables). Every other
 * acquisition (horizontal sections, table cells, headers and footers, notes,
 * text boxes and frames) keeps the exact-state convergence without it.
 *
 * Each reflow pass lays the paragraph's lines out against the drawings
 * where the pass before left them, then places every drawing from those
 * lines. A drawing positioned relative to its character or line follows its
 * text, so its own exclusion can move it; and one that a table has moved
 * lies in other text than the one it was positioned from, so the two can
 * feed each other.
 *
 * Table moves. A drawing that a table has moved never moves back. From the
 * pass in which a table first moves it, it takes, along each axis, the
 * farther of the position its text gives it and the position it had after
 * the pass before (`held`), and is then moved clear of the tables it covers
 * there, and of the drawings it may not overlap, in one search that moves
 * it forward along either axis only (uprightDrawingMovePt). The set of drawings a table has moved only grows, and their
 * positions only grow along both axes, so no pass returns such a drawing
 * to an earlier position: a table move cannot make the passes repeat.
 *
 * Convergence. The passes end at the first one that leaves every drawing
 * where the pass before left it; its lines are then laid out against the
 * drawings exactly where they lie. What can keep them from ending is the
 * reflow of the drawings no table moved (positions that repeat with a
 * period longer than one pass), or positions that keep changing past the
 * pass limit. Either ends in the hold pass (`exact`): one more pass lays
 * the lines out against the drawings of the last pass and places every
 * wrapped drawing where that pass left it, whatever its text now gives.
 * That pass depends on no further one, so a paragraph takes at most the
 * pass limit plus one passes and its reflow always ends; every position a
 * pass leaves is clear of the upright tables, so the held ones are too.
 */
export type AnchorReflowMoves = Readonly<{
  /** Where each drawing lay after the pass before, by occurrence: those a
   * table has moved, or in the hold pass every wrapped drawing. */
  held: ReadonlyMap<string, Readonly<{ xPt: number; yPt: number }>>;
  /** The hold pass: a drawing lies exactly at its `held` position. */
  exact: boolean;
  /** Written by the pass: where each wrapped drawing lies after it, and
   * whether a table has moved it in this pass or an earlier one. */
  placed: Map<string, Readonly<{ xPt: number; yPt: number; moved: boolean }>>;
}>;

/** Single acquisition seam from public/parser paragraph input to retained geometry.
 * Existing `measureParagraph` remains the sole segment and line-break owner. */
class ParagraphAnchorReflowNonConvergenceError extends LayoutInvariantError {
  readonly reason: 'cycle' | 'limit';
  readonly states: readonly string[];
  readonly occurrenceCapacity: number;

  constructor(
    reason: 'cycle' | 'limit',
    states: readonly string[],
    occurrenceCapacity: number,
  ) {
    super(
      'NON_CONVERGENCE',
      `parser-owned paragraph anchor reflow did not converge (${reason}; ${occurrenceCapacity} occurrences; ${states.length} states)`,
    );
    this.name = 'ParagraphAnchorReflowNonConvergenceError';
    this.reason = reason;
    this.states = Object.freeze([...states]);
    this.occurrenceCapacity = occurrenceCapacity;
  }
}

/** What callers may read of the measurement beside the layout. The measured
 * segments are optional: they hold the document's text service, so a
 * result another document made comes without them (reload-paragraph-cache.ts). */
export type ParagraphMeasurementOutcome = Omit<MeasuredParagraph, 'lines'> & Readonly<{
  lines: readonly (Omit<MeasuredParagraph['lines'][number], 'layout'> & Readonly<{
    layout: Omit<LayoutLine, 'segments'> & Partial<Pick<LayoutLine, 'segments'>>;
  }>)[];
}>;

export interface AcquiredParagraphResult {
  readonly measured: ParagraphMeasurementOutcome;
  readonly layout: ParagraphLayout;
  readonly layoutWithCarriedNoteMarginBottom?: (marginBottomPt: number) => ParagraphLayout;
}

/** Project retained wrap exclusions onto the float-wrap geometry authority. */
function wrapExclusionFloatRects(
  exclusions: readonly WrapExclusion[],
  squareWrapGap: DocxCompatProfile['squareWrapGap'] = 'fit',
): FloatRect[] {
  return exclusions.map((exclusion, index) => ({
    kind: 'shape' as const,
    mode: exclusion.wrap === 'topAndBottom' ? 'topAndBottom' as const : 'square' as const,
    authoredWrap: exclusion.wrap,
    wrapPolygon: exclusion.polygon,
    imageKey: exclusion.id,
    imageX: exclusion.bounds.xPt,
    imageY: exclusion.bounds.yPt,
    imageW: exclusion.bounds.widthPt,
    imageH: exclusion.bounds.heightPt,
    xLeft: exclusion.bounds.xPt,
    xRight: exclusion.bounds.xPt + exclusion.bounds.widthPt,
    yTop: exclusion.bounds.yPt,
    yBottom: exclusion.bounds.yPt + exclusion.bounds.heightPt,
    side: exclusion.wrapSide ?? 'bothSides',
    distLeft: 0, distRight: 0, distTop: 0, distBottom: 0,
    paraId: index,
    ...(exclusion.anchorLineExemptTopPt === undefined
      ? {} : { exemptLineTopPt: exclusion.anchorLineExemptTopPt }),
    ...(exclusion.topEdgeInclusiveFromYPt === undefined
      ? {} : { topEdgeInclusiveFromYPt: exclusion.topEdgeInclusiveFromYPt }),
    ...(exclusion.bandStartInclusive === true ? { bandStartInclusive: true as const } : {}),
    ...(exclusion.leastBoundedGapPt !== undefined ? { leastBoundedGapPt: exclusion.leastBoundedGapPt }
      // A drawing; before mode 15 a positioned table too, which has no anchor
      // occurrence and, unlike a frame, belongs to the page.
      : squareWrapGap !== 'fit' && exclusion.wrap === 'square' && (exclusion.anchorOccurrenceId !== undefined
        || (squareWrapGap === 'sole' && exclusion.verticalOwnership === 'page'))
        ? { leastBoundedGapPt: WORD_SQUARE_WRAP_LEAST_GAP_PT } : {}),
    ...(exclusion.dropCap === true ? { dropCap: true as const } : {}),
  }));
}

/** WORD_MODE14_COLUMN_LINE_START_ORIGIN: the left edge of the first free gap
 * of the anchor paragraph first-line band, around other paragraphs' floats. */
function wordMode14ColumnLineStartOrigin(
  column: AnchorFrameRect,
  externalExclusions: readonly WrapExclusion[],
  paragraphOccurrenceIds: ReadonlySet<string>,
  bandTopPt: number,
  bandHeightPt: number,
): number {
  const others = externalExclusions.filter((exclusion) =>
    exclusion.anchorOccurrenceId === undefined
      || !paragraphOccurrenceIds.has(exclusion.anchorOccurrenceId));
  if (others.length === 0) return column.xPt;
  return firstFreeGapLeftPt(
    wrapExclusionFloatRects(others),
    bandTopPt,
    bandHeightPt,
    column.xPt,
    column.xPt + column.widthPt,
  ) ?? column.xPt;
}

/** WORD_MODE14_TIGHT_ANCHOR_LINE_REWRAP: host lines (laid out without their
 * own objects) whose content the unpadded tight polygon does not meet. */
function wordMode14AnchorLineExemptions(
  paragraph: ParagraphAcquisitionInput,
  options: ParagraphAcquisitionOptions,
  layout: ParagraphLayout,
  ownedExclusions: readonly WrapExclusion[],
): ReadonlyMap<string, number> {
  const exemptions = new Map<string, number>();
  if (!compatOf(options.environment).mode14TightAnchor) return exemptions;
  for (const exclusion of ownedExclusions) {
    if (exclusion.wrap !== 'tight' || exclusion.anchorOccurrenceId === undefined) continue;
    const line = layout.lines.find((candidate) => candidate.placements.some((placement) =>
      placement.kind === 'anchor-host'
        && placement.anchorOccurrenceId === exclusion.anchorOccurrenceId));
    if (!line) continue;
    let left = Number.POSITIVE_INFINITY;
    let right = Number.NEGATIVE_INFINITY;
    for (const placement of line.placements) {
      if (placement.kind !== 'text' && placement.kind !== 'resource' && placement.kind !== 'tab') continue;
      const bounds = placement.bounds;
      if (!bounds || !(bounds.widthPt > 0)) continue;
      left = Math.min(left, bounds.xPt);
      right = Math.max(right, bounds.xPt + bounds.widthPt);
    }
    if (!(right > left)) {
      // An empty line holds only the paragraph mark, one mark em wide.
      left = line.bounds.xPt;
      right = left + getDefaultFontSize(paragraph);
    }
    if (!polygonMeetsRect(exclusion.polygon, line.bounds.yPt, line.bounds.heightPt, left, right)) {
      exemptions.set(exclusion.anchorOccurrenceId, line.bounds.yPt);
    }
  }
  return exemptions;
}

/**
 * Reference frames of a drawing anchored in a vertical section, all on the
 * upright physical page that `word-vertical-section-physical-drawing-layer`
 * resolves positionH/positionV on, so no anchor mixes the section-logical and
 * physical coordinate spaces.
 *
 * `page` and `margin` invert the section's logical page box and margins
 * exactly ({@link uprightPhysicalPageFrames}). The flow-owned references are
 * the physical images of the logical flow geometry: the block axis of a
 * vertical section is the physical horizontal axis and its inline axis the
 * physical vertical one. Their placement rules are the registered
 * `word-vertical-section-flow-anchor-frames` observation:
 * - `column` (positionH) starts at the image of the anchor paragraph's
 *   block-start edge and ends at the physical right edge of the column box;
 * - `character` (positionH) holds the object against the physical left edge
 *   of the anchor line, outside the line when lines progress leftward and
 *   from that edge when they progress rightward;
 * - `paragraph` (positionV) starts at the column's physical top;
 * - `line` (positionV) starts at the start of the character before the
 *   anchor, or at the line start when none precedes it.
 * The `character` and `line` frames carry no extent of their own: alignment
 * against them keeps the offset-zero position.
 */
function verticalSectionReferenceFrames(input: Readonly<{
  frames: NonNullable<ParagraphAcquisitionOptions['anchorFrames']>;
  logicalToPhysical: Matrix2DData;
  writingMode: WritingMode;
  cellBounds: LayoutRect | null;
  paragraphTopPt: number;
  line: LineLayout;
  host: Extract<ParagraphPlacement, { kind: 'anchor-host' }>;
  acquisition: Readonly<AnchorAcquisitionInput>;
}>): AnchorReferenceFramesInput {
  const { frames, logicalToPhysical: toPhysical } = input;
  const pageFrames = uprightPhysicalPageFrames(
    { page: frames.page ?? null, margin: frames.margin ?? null },
    input.writingMode,
  );
  const cell = input.cellBounds ? transformRect(toPhysical, input.cellBounds) : null;
  // The character frame holds the object by its edge, so it needs the size
  // the frame resolution will use: wp14:sizeRelH/sizeRelV resolve against the
  // page and margin frames only. The column, paragraph and line frames leave
  // all size arithmetic (alignment) to `resolveAnchorFrame`.
  const objectWidthPt = resolveAnchorObjectSize(input.acquisition, {
    page: cell ?? pageFrames.page,
    margin: cell ?? pageFrames.margin,
    column: null,
    paragraph: null,
    line: null,
    character: null,
    pageParity: frames.pageParity ?? null,
  })?.widthPt ?? 0;
  const logicalColumn = frames.column ?? frames.margin ?? frames.page;
  const column = logicalColumn ? transformRect(toPhysical, logicalColumn) : null;
  const lineBox = transformRect(toPhysical, input.line.bounds);
  // Sign of the physical x advance per logical block-axis advance: negative
  // when lines progress leftward (vertical-rl), positive when rightward.
  const linesProgressLeftward = toPhysical.c < 0;
  const paragraphEdgeX = transformPoint(toPhysical, {
    xPt: input.line.bounds.xPt,
    yPt: input.paragraphTopPt,
  }).xPt;
  const precedingStartPt = precedingCharacterStartPt(input.line, input.host);
  const lineOriginY = transformPoint(toPhysical, {
    xPt: precedingStartPt,
    yPt: input.line.bounds.yPt,
  }).yPt;
  const characterX = linesProgressLeftward
    ? lineBox.xPt - objectWidthPt
    : lineBox.xPt;
  return {
    page: cell ?? pageFrames.page,
    margin: cell ?? pageFrames.margin,
    column: cell ?? (column ? {
      xPt: paragraphEdgeX,
      yPt: column.yPt,
      widthPt: Math.max(0, column.xPt + column.widthPt - paragraphEdgeX),
      heightPt: column.heightPt,
    } : null),
    paragraph: column ? { ...column } : null,
    line: { xPt: lineBox.xPt, yPt: lineOriginY, widthPt: lineBox.widthPt, heightPt: 0 },
    character: {
      xPt: characterX,
      yPt: lineBox.yPt,
      widthPt: Math.max(0, objectWidthPt),
      heightPt: lineBox.heightPt,
    },
    pageParity: frames.pageParity ?? null,
    pageBandDistances: frames.pageBandDistances ?? null,
  };
}

/** Logical inline start of the last text character placed before `host` on
 * its line, or the line start when no character precedes it. */
function precedingCharacterStartPt(
  line: LineLayout,
  host: Extract<ParagraphPlacement, { kind: 'anchor-host' }>,
): number {
  const hostPt = host.bounds.xPt;
  let bestEnd = -Infinity;
  let bestStart = line.bounds.xPt;
  for (const placement of line.placements) {
    if (placement.kind !== 'text') continue;
    for (const cluster of placement.clusters) {
      const start = placement.origin.xPt + cluster.offset.xPt;
      const end = start + cluster.advancePt;
      if (end <= hostPt + 1e-6 && end > bestEnd) {
        bestEnd = end;
        bestStart = start;
      }
    }
  }
  return bestStart;
}

function wordMode14ColumnOriginApplies(
  acquisition: AnchorAcquisitionInput,
  options: ParagraphAcquisitionOptions,
): boolean {
  return compatOf(options.environment).mode14ColumnLineStartOrigin
    && options.ordinaryFlow
    && acquisition.simplePosition.enabled !== true
    && acquisition.horizontal.relativeFromStatus === 'valid'
    && acquisition.horizontal.relativeFrom === 'column'
    && acquisition.horizontal.choice.kind === 'offset';
}

function measurementPlacement(
  options: ParagraphAcquisitionOptions,
  exclusions: readonly WrapExclusion[],
  observeBand?: (topPt: number, heightPt: number, moved: boolean) => void,
): MeasurementPlacement {
  if (exclusions.length === 0) return options.placement;
  if (options.placement.wrap) {
    throw new Error('Conflicting paragraph wrap authorities: placement.wrap and effective exclusions');
  }
  const pageReference = options.anchorFrames?.page;
  const { squareWrapGap: bodyWrapGap, throughWrapStepsLines } = compatOf(options.environment);
  // WORD_SQUARE_WRAP_GAP: its rule before mode 15 is one of the other stories.
  const squareWrapGap = bodyWrapGap === 'sole'
    && (options.source.story === 'header' || options.source.story === 'footer') ? 'fit' : bodyWrapGap;
  const exclusionOracle = createFloatWrapOracle(wrapExclusionFloatRects(exclusions, squareWrapGap), {
          xLeftPt: pageReference?.xPt ?? options.placement.paragraphXPt,
          xRightPt: pageReference
            ? pageReference.xPt + pageReference.widthPt
            : options.placement.paragraphXPt + options.placement.availableWidthPt,
          readingDirection: options.context.baseRtl ? 'rtl' : 'ltr',
          stepThroughPolygons: throughWrapStepsLines,
          soleGapHoldsLine: squareWrapGap === 'sole',
        });
  // WORD_COVERED_COLUMN_LINE
  const { columnEndYPt } = options.placement;
  const heldAtEnd = (fromPt: number, toPt: number): number => (
    columnEndYPt !== undefined && toPt > columnEndYPt ? Math.max(fromPt, columnEndYPt) : toPt);
  const wrap: WrapOracle = columnEndYPt === undefined ? exclusionOracle : {
    ...exclusionOracle,
    lineWindow(input) {
      const window = exclusionOracle.lineWindow(input);
      const topYPt = heldAtEnd(input.topYPt, window.topYPt);
      return topYPt === window.topYPt ? window
        : { topYPt, xOffsetPt: 0, maximumWidthPt: input.maximumWidthPt };
    },
    skipTopAndBottomBands: (input) => heldAtEnd(input.yPt, exclusionOracle.skipTopAndBottomBands(input)),
  };
  return {
    ...options.placement,
    wrap: observeBand ? {
      hasExclusions: wrap.hasExclusions,
      statesLeastGaps: wrap.statesLeastGaps,
      lineWindow(input) {
        const result = wrap.lineWindow(input);
        observeBand(Math.max(input.topYPt, result.topYPt), input.probeHeightPt,
          result.topYPt !== input.topYPt);
        return result;
      },
      skipTopAndBottomBands(input) {
        const result = wrap.skipTopAndBottomBands(input);
        observeBand(Math.max(input.yPt, result), 0, result !== input.yPt);
        return result;
      },
      clearBreak(query) {
        const result = wrap.clearBreak!(query);
        // The break's line decides; a `nextLine` restart is a later
        // lineWindow query, observed there.
        observeBand(query.breakLineTopYPt, query.breakLineProbeHeightPt, result === 'sameLine');
        return result;
      },
      stripEnd: wrap.stripEnd,
    } : wrap,
  };
}

/** WORD_KEEP_LINES_PICTURE_STRIPS: while the lines from `first` on reach past
 * the end of their strip, they start again after it. A round starts below the
 * one before it, so the rounds end also where a line has no height or the
 * exclusions place it whatever its window. */
function measureInPictureStrips(
  placement: MeasurementPlacement,
  spaceBeforeFollowsFloat: boolean,
  measure: (placement: MeasurementPlacement) => MeasuredParagraph,
  observeBand?: (topPt: number, heightPt: number, moved: boolean) => void,
): MeasuredParagraph {
  const { paragraphXPt, availableWidthPt } = placement;
  const wrap = placement.wrap!;
  const startsParagraph = placement.keepsLinesInStrip !== 'afterFirst';
  const pageExtentPt = (startsParagraph ? placement.keepsLinesInStrip?.pageExtentPt : undefined) ?? Number.POSITIVE_INFINITY;
  const whole = measure(placement);
  let measured = whole;
  let first = 0;
  let fromPt = Number.NEGATIVE_INFINITY;
  const requestedSpaceBeforePt = startsParagraph && !placement.suppressSpaceBefore ? measured.requestedSpaceBeforePt : 0;
  // Under WORD_SPACE_BEFORE_BELOW_FLOAT the measurement itself adds it again.
  const restartSpacePt = spaceBeforeFollowsFloat ? 0 : requestedSpaceBeforePt;
  let startPt = placement.startYPt + requestedSpaceBeforePt;
  let fillsStrip = !startsParagraph;
  for (let index = startsParagraph ? 0 : 1; index < measured.lines.length; index += 1) {
    const line = measured.lines[index]!;
    // The first line leaves its strip where no gap holds its first word.
    const before = measured.lines[index - 1] ?? { topYPt: startPt, advancePt: line.advancePt };
    const endPt = wrap.stripEnd!(before.topYPt, before.advancePt, line.topYPt, line.advancePt,
      paragraphXPt, availableWidthPt);
    if (endPt === null || (index === 0 && endPt === line.topYPt)) continue;
    if (fillsStrip) {
      fillsStrip = false;
      first = index;
      // The line asks for its window at the end of the line before, which can
      // lie above the place where it stands.
      fromPt = before.topYPt + before.advancePt / 2;
      startPt = line.topYPt;
      continue;
    }
    const restartPt = endPt + restartSpacePt;
    if (!(restartPt > startPt)) continue;
    startPt = restartPt;
    observeBand?.(restartPt, 0, true);
    measured = measure({ ...placement, wrap: { ...wrap, lineWindow: (input) => wrap.lineWindow(
      input.topYPt >= fromPt && input.topYPt < restartPt ? { ...input, topYPt: restartPt } : input) } });
    index = first;
  }
  // Higher than a page with the strips above it, the paragraph cannot stand in
  // one: it moves to the next page, or breaks here, as without the rule.
  const last = measured.lines.at(-1);
  return last !== undefined && last.topYPt + last.advancePt - placement.startYPt > pageExtentPt ? whole : measured;
}

function canonicalOwnedExclusions(
  layout: ParagraphLayout,
  occurrenceIds: ReadonlySet<string>,
): readonly WrapExclusion[] {
  const byOccurrence = new Map<string, WrapExclusion>();
  for (const exclusion of layout.exclusions) {
    const occurrenceId = exclusion.anchorOccurrenceId;
    if (!occurrenceId || !occurrenceIds.has(occurrenceId)) continue;
    if (byOccurrence.has(occurrenceId)) {
      throw new Error(`Paragraph anchor occurrence produced duplicate exclusions: ${occurrenceId}`);
    }
    byOccurrence.set(occurrenceId, exclusion);
  }
  return Object.freeze([...byOccurrence.values()]);
}

function exclusionSetState(exclusions: readonly WrapExclusion[]): string {
  return stableFingerprint('paragraph-effective-wrap-exclusions', exclusions.map((exclusion) => ({
    id: exclusion.id,
    ...(exclusion.anchorOccurrenceId === undefined
      ? {} : { occurrenceId: exclusion.anchorOccurrenceId }),
    wrap: exclusion.wrap,
    ...(exclusion.wrapSide === undefined ? {} : { wrapSide: exclusion.wrapSide }),
    bounds: exclusion.bounds,
    polygon: exclusion.polygon,
    ...(exclusion.verticalOwnership === undefined
      ? {} : { verticalOwnership: exclusion.verticalOwnership }),
    ...(exclusion.anchorLineExemptTopPt === undefined
      ? {} : { anchorLineExemptTopPt: exclusion.anchorLineExemptTopPt }),
    ...(exclusion.topEdgeInclusiveFromYPt === undefined
      ? {} : { topEdgeInclusiveFromYPt: exclusion.topEdgeInclusiveFromYPt }),
    ...(exclusion.wordMode14TightAnchor === true ? { wordMode14TightAnchor: true } : {}),
    ...(exclusion.bandStartInclusive === true ? { bandStartInclusive: true } : {}),
    ...(exclusion.leastBoundedGapPt === undefined ? {} : { leastBoundedGapPt: exclusion.leastBoundedGapPt }),
    ...(exclusion.dropCap === true ? { dropCap: true } : {}),
  })));
}

function externalExclusionOccurrenceIds(
  exclusions: readonly WrapExclusion[],
): ReadonlySet<string> {
  const occurrenceIds = new Set<string>();
  for (const exclusion of exclusions) {
    const occurrenceId = exclusion.anchorOccurrenceId;
    if (!occurrenceId) continue;
    if (occurrenceIds.has(occurrenceId)) {
      throw new Error(`Duplicate external paragraph exclusion occurrence: ${occurrenceId}`);
    }
    occurrenceIds.add(occurrenceId);
  }
  return occurrenceIds;
}

function mergeParagraphExclusions(
  external: readonly WrapExclusion[],
  owned: readonly WrapExclusion[],
): readonly WrapExclusion[] {
  const externallyOwned = externalExclusionOccurrenceIds(external);
  return Object.freeze([
    ...external,
    ...owned.filter((exclusion) =>
      !exclusion.anchorOccurrenceId || !externallyOwned.has(exclusion.anchorOccurrenceId)),
  ]);
}

function mergeAnchorCollisions(
  external: readonly DrawingMLCollisionEntryPt[],
  owned: readonly DrawingMLCollisionEntryPt[],
): readonly DrawingMLCollisionEntryPt[] {
  const externalOccurrences = new Set<string>();
  for (const entry of external) {
    if (externalOccurrences.has(entry.occurrenceId)) {
      throw new Error(`Duplicate external anchor collision occurrence: ${entry.occurrenceId}`);
    }
    externalOccurrences.add(entry.occurrenceId);
  }
  return Object.freeze([
    ...external,
    ...owned.filter((entry) => !externalOccurrences.has(entry.occurrenceId)),
  ]);
}

/** The entries of `frames` for the anchor occurrences of `paragraph`, in
 * run order, as a key; null when it holds none of them. */
function ownAnchorFramesKey(
  paragraph: ParagraphAcquisitionInput,
  frames: ReadonlyMap<string, LayoutRect> | undefined,
): string | null {
  if (!frames || frames.size === 0) return null;
  let own: Array<readonly [string, LayoutRect]> | null = null;
  for (const run of paragraph.runs) {
    if (!anchoredPayloadRun(run)) continue;
    const occurrenceId = run.anchorAcquisitionInput!.occurrenceId;
    const frame = frames.get(occurrenceId);
    if (frame) (own ??= []).push([occurrenceId, frame]);
  }
  return own ? JSON.stringify(own) : null;
}

/**
 * The line key keeps the weak-map paragraph identity (runs, paragraph mark,
 * numbering) plus every input read by measureParagraph/buildSegments/layoutLines:
 * width/X, paragraph context, measurer, text/math services, vertical glyphs,
 * document compatibility settings, continuation, and field/note values only
 * for runs that consume them. Page/flow IDs, source, border/shading/trailing
 * extent, anchor frames/collisions, source-range rebasing, and page writing
 * frame are consumed by retained placement, so only the exact v1 key owns them.
 * startYPt, maximumYPt, and suppressed space-before are also exact-placement
 * inputs. Active line grids and wrap authorities are gated below before line
 * reuse; the exact key still includes all of their original facts.
 */
const NO_ANCHOR_COLLISIONS: readonly DrawingMLCollisionEntryPt[] = Object.freeze([]);

function percentageHorizontalRuleRun(run: ParagraphAcquisitionInput['runs'][number]): boolean {
  return run.type === 'shape' && ((run as Partial<ParagraphShapeRun>).horizontalRule?.widthFraction ?? null) !== null;
}

function referenceKey(cache: ParagraphAcquisitionRuntimeCache, services: import('./types.js').LayoutServices | undefined): number | null {
  const results = services && referenceResultsOf(services);
  return results ? cache.objectIdentity(results) : null;
}

function paragraphAcquisitionKey(
  cache: ParagraphAcquisitionRuntimeCache,
  paragraph: ParagraphAcquisitionInput,
  options: ParagraphAcquisitionOptions,
  continuation?: Parameters<typeof measureParagraph>[5],
  lineOnly = false,
): string {
  const layoutServices = options.environment.layoutServices;
  const verticalGlyphMeasurement = options.environment.verticalGlyphMeasurement;
  const anchorFrames = options.anchorFrames;
  const hasAnchoredPayload = !lineOnly && paragraph.runs.some(anchoredPayloadRun);
  const hasCompleteTextBox = !lineOnly && paragraph.runs.some((run) =>
    run.type === 'shape' && run.textBoxInput?.kind === 'complete');
  const {
    wrap,
    clearStopYPt,
    columnEndYPt,
    ...plainPlacement
  } = options.placement;
  // The clear stop changes only a paragraph with a clearing break (§17.3.3.1
  // w:clear); every other paragraph keeps its key without it.
  const clears = !lineOnly && paragraph.runs.some((run) =>
    run.type === 'break' && (run as BreakRunLayoutFacts).clear !== undefined);
  const context = options.context;
  const environment = options.environment;
  // Decimal acquisition consumes the active provider before final placement.
  // Key both exact results and reusable measured lines by its existing identity
  // ordinals. The provider stays stable during this synchronous acquisition;
  // later lifecycle/method changes must miss. Default/nondecimal paths perform
  // no provider read or instantiation, and keep their original identity tuple.
  const orderingEngine = (hasRtlDecimalTabCapability(context.baseRtl, context.tabStops)
    || (environment.nativeUnitMinimumBandPt !== undefined
      && layoutServices?.text.acquireProjectableNativeUnits !== undefined))
    ? lineOrderEngineIdentity() : undefined;
  // Page-field values (ECMA-376 Part 1 §17.16.5.44 PAGE, §17.16.5.42 NUMPAGES,
  // §17.16.5.13 DATE, §17.16.5.65 TIME) reach measurement only through a field
  // run's result (resolveFieldText), and note numbers (§17.11) only through a
  // note reference mark (segment-builder). A paragraph of nothing but text,
  // break and ptab runs therefore lays out identically under any of them, so
  // its key must not carry them: field convergence re-acquires the whole
  // document once the page count is known, and every unchanged placement would
  // otherwise miss again (each miss charged to the session's operational miss
  // budget, runtime-state.ts). Any other run kind hands the whole environment
  // to a nested acquisition (text box story, anchor, math), so its exact
  // placement stays keyed by all of them. The line key, consumed only by
  // measureParagraph, keeps its narrower gate.
  const hasFieldRun = paragraph.runs.some((run) => run.type === 'field');
  const hasNoteReference = paragraph.runs.some((run) =>
    run.type === 'text' && run.noteRef !== undefined);
  const nestsEnvironment = !lineOnly && paragraph.runs.some((run) =>
    run.type !== 'text' && run.type !== 'field' && run.type !== 'break' && run.type !== 'ptab');
  const keysPageFields = hasFieldRun || nestsEnvironment;
  const keysNotes = hasNoteReference || nestsEnvironment;
  // Placement's wrap identity preceded measurer identities in the original
  // tuple. Preserve that ordinal assignment order while keeping the default
  // path to its one existing two-element array (no empty spread allocation).
  const wrapIdentity = !lineOnly && wrap ? cache.objectIdentity(wrap) : null;
  const measurementIdentities = [
    cache.objectIdentity(options.measurer.context),
    cache.objectIdentity(options.measurer.fontFamilyClasses),
  ];
  if (orderingEngine) measurementIdentities.push(
    cache.objectIdentity(orderingEngine.engine),
    cache.objectIdentity(orderingEngine.token),
    cache.objectIdentity(orderingEngine.compute),
    cache.objectIdentity(orderingEngine.reorder),
  );
  // Fixed-order tuples avoid the recursive generic fingerprint cost on this hot
  // path. A different property insertion order may conservatively miss for the
  // explicitly JSON-valued geometry below, but can never alias different facts.
  return `${lineOnly ? 'paragraph-line-breaking-v1' : 'paragraph-acquisition-v1'}:${JSON.stringify([
    lineOnly ? null : options.id,
    lineOnly ? null : [options.source.story, options.source.storyInstance, options.source.path],
    lineOnly ? null : options.flowDomainId,
    lineOnly ? null : options.ordinaryFlow,
    // Story/ordinary-flow/cell ownership now changes first-line measurement,
    // not merely retained placement. Own the same admission in both keys.
    numberedWindowScopeEligible(options),
    // Retained line page-edge overhang (WORD_AUTO_MULTIPLE_LINE_PAGE_FIT).
    wordAutoMultipleOverhangScope(paragraph, options),
    lineOnly
      ? [plainPlacement.paragraphXPt, plainPlacement.availableWidthPt, plainPlacement.noWrap ?? false]
      : [
          plainPlacement.startYPt,
          plainPlacement.paragraphXPt,
          plainPlacement.availableWidthPt,
          plainPlacement.maximumYPt,
          plainPlacement.suppressSpaceBefore,
          plainPlacement.noWrap ?? false,
          wrapIdentity,
          ...(clears ? [clearStopYPt ?? null] : []),
          ...(columnEndYPt === undefined ? [] : ['end', columnEndYPt]),
          ...(plainPlacement.keepsLinesInStrip === undefined ? []
            : plainPlacement.keepsLinesInStrip === 'afterFirst' ? ['afterFirst']
              : ['all', plainPlacement.keepsLinesInStrip.pageExtentPt ?? null]),
        ],
    [
      context.lineGrid.active,
      context.lineGrid.pitchPt,
      context.sectionDocumentGrid === true,
      context.characterGrid.active,
      context.characterGrid.kind,
      context.characterGrid.deltaPt,
      context.rightIndentGrid.pitchPt,
      context.rightIndentGrid.paragraphAllowsAdjustment,
      context.physicalIndentLeftPt,
      context.physicalIndentRightPt,
      context.firstIndentPt,
      context.lineSpacing
        ? [
            context.lineSpacing.value,
            context.lineSpacing.rule,
            context.lineSpacing.explicit ?? null,
          ]
        : null,
      context.spaceBeforePt,
      context.spaceAfterPt,
      context.baseRtl,
      // Decimal-tab acquisition also consumes the final ordering policy.
      context.runDirectionUnauthored === true,
      context.isJustified,
      context.stretchLastLine,
      context.tabStops.map((stop) => [stop.pos, stop.alignment, stop.leader]),
      context.hasRuby,
      context.hasEastAsianText,
      cache.kinsokuKey(context.kinsoku),
      // Tagged optional fields cannot collide with one another or shift an
      // untagged scalar into another semantic position. Document rules own
      // compatibility textbox children even when this host is paragraph-OFF.
      ...(context.lineEdgeRules ? [['line-edge-rules', cache.kinsokuKey(context.lineEdgeRules)]] : []),
      ...(context.documentKinsoku ? [['textbox-document-rules', cache.kinsokuKey(context.documentKinsoku)]] : []),
      // The established rules a paragraph falls back to (WORD_KINSOKU_TABLES,
      // paragraph-measure.ts) are derived from the same settings but not
      // from the per-language tables alone.
      ...(context.established ? [['established-rules', cache.kinsokuKey(context.established.kinsoku),
        context.established.lineEdgeRules ? cache.kinsokuKey(context.established.lineEdgeRules) : null,
        context.established.documentKinsoku ? cache.kinsokuKey(context.established.documentKinsoku) : null,
        context.established.cjkClosingMarkHang ?? null]] : []),
      context.defaultTabPt,
      context.overflowPunct ?? true,
      context.cjkClosingMarkHang ?? null,
      context.numberingMarkerGeometry
        ? JSON.stringify(context.numberingMarkerGeometry)
        : null,
      context.mathDefJc ?? null,
      ...(lineOnly ? [context.characterGrid.pitchPt] : []),
      // A percentage horizontal rule takes its length from the page width
      // without margins (WORD_VML_HORIZONTAL_RULE_PERCENT), which reusable
      // lines (keyed without the anchor frames) would otherwise not see.
      paragraph.runs.some(percentageHorizontalRuleRun)
        ? ['hr-reference', options.anchorFrames?.margin?.widthPt ?? null] : null,
    ],
    measurementIdentities,
    [
      keysPageFields ? environment.pageIndex : null,
      keysPageFields ? environment.totalPages : null,
      keysPageFields ? environment.displayPageNumber ?? null : null,
      keysPageFields ? environment.pageNumberFormat ?? null : null,
      keysPageFields ? environment.currentDateMs ?? null : null,
      // The paragraph's own reference fields make it another object
      // (withReferenceResults); a nested story reads them from the services.
      nestsEnvironment ? referenceKey(cache, layoutServices) : null,
      // One ordinal per session's exact note numbers and per-note formats.
      !keysNotes ? null : cache.noteNumberingKey(
        environment.noteNumbers ?? EMPTY_NOTE_NUMBERS, environment.noteNumbering?.formats,
      ),
      keysNotes ? environment.noteReferenceNumber ?? null : null,
      !keysNotes ? null : environment.noteNumbering
        ? [
          environment.noteNumbering.footnote.format,
          environment.noteNumbering.footnote.start,
          environment.noteNumbering.endnote.format,
          environment.noteNumbering.endnote.start,
        ]
        : null,
      lineOnly ? null : environment.pageWritingMode,
      environment.inlineObjectRunLeadingAdmitted === true,
      // Equal numeric widths from frame/table/unknown callers do not grant
      // the fixed-body source topology used by native level units.
      environment.nativeUnitMinimumBandPt ?? null,
      environment.nativeUnitMinimumBandPt === undefined ? null
        : layoutServices?.text.acquireProjectableNativeUnits !== undefined,
      environment.verticalCJK ?? null,
      // Frame direction affects measured mark lines and exact-line allocation too.
      environment.verticalPageFrame ?? null,
      environment.nonHorizontalContainerFlow ?? null,
      environment.verticalFrameLines ?? null,
      // The profile owns acquired kerning, justified-compression, manual-break
      // expansion (decimal order model) and numbering-indent decisions.
      cache.compatProfileKey(compatOf(environment)),
      environment.documentHasEastAsianText,
      environment.characterSpacingControl ?? null,
      environment.resolvedLocalFonts
        ? cache.objectIdentity(environment.resolvedLocalFonts)
        : null,
      cache.fingerprintOrdinal(layoutServices?.text.fingerprint ?? null),
      cache.fingerprintOrdinal(layoutServices?.images.fingerprint ?? null),
      cache.fingerprintOrdinal(layoutServices?.math.fingerprint ?? null),
      cache.fingerprintOrdinal(layoutServices?.verticalGlyphFingerprint ?? null),
      cache.fingerprintOrdinal(verticalGlyphMeasurement?.fingerprint ?? null),
      environment.showTrackedChanges === true,
      // The markup resolver lazily registers story-only authors in lookup
      // order (track-changes.ts). Both exact and line hits skip those lookups:
      // a fresh pass must acquire again even when this paragraph reads no
      // page fields, or a later author's colour can inherit the skipped slot.
      environment.showTrackedChanges === true && environment.revisionAuthorColor
        ? cache.objectIdentity(environment.revisionAuthorColor) : null,
      ...(lineOnly ? [
        environment.positionExtendsLineBox !== false,
      ] : []),
    ],
    lineOnly ? null : JSON.stringify(options.exclusions),
    // By a number that stands for the entries' exact content
    // (drawingMLCollisionEntriesVersion): a page's registry grows by the
    // drawings of each paragraph, and spelling it out for every anchoring
    // paragraph made the keys of a page quadratic in its drawings.
    lineOnly || !hasAnchoredPayload ? null
      : drawingMLCollisionEntriesVersion(cache, options.anchorCollisions ?? NO_ANCHOR_COLLISIONS),
    // By the version of the page's table boxes, which stands for their
    // content: a later pass that places the same tables reuses the
    // acquisition.
    ...(lineOnly || !hasAnchoredPayload || !options.uprightTables ? [null, null] : [
      options.uprightTables.index?.tableBoxesVersion ?? 0,
      options.uprightTables.planned ? JSON.stringify(options.uprightTables.planned) : null,
    ]),
    lineOnly || !hasAnchoredPayload ? null : options.paragraphAnchorReferenceDeltaPt ?? null,
    lineOnly || !hasAnchoredPayload || !options.deferredAnchorOccurrenceIds?.size
      ? null : [...options.deferredAnchorOccurrenceIds].sort(),
    lineOnly || !hasAnchoredPayload || !options.hostAnchorLiftsPt?.size
      ? null : JSON.stringify([...options.hostAnchorLiftsPt].sort(([left], [right]) => left.localeCompare(right))),
    // By the frames of this paragraph's own anchors only: the frames kept
    // for the other drawings of its page do not reach its acquisition.
    lineOnly || !hasAnchoredPayload ? null : ownAnchorFramesKey(paragraph, options.frozenAnchorFrames),
    lineOnly || !hasAnchoredPayload ? null : ownAnchorFramesKey(paragraph, options.pinnedAnchorFrames),
    continuation ? JSON.stringify(continuation) : null,
    lineOnly ? null : options.paragraphBorderEdges
      ? [options.paragraphBorderEdges.top, options.paragraphBorderEdges.bottom,
          options.paragraphBorderEdges.gapBeforePt ?? 0, options.paragraphBorderEdges.gapAfterPt ?? 0]
      : null,
    lineOnly ? null : options.frameGroupMember ?? null,
    lineOnly ? null : options.trailingExtentPt ?? null,
    lineOnly ? null : options.containerShading ?? null,
    options.continuesFromPrevious ?? null,
    lineOnly ? null : options.sourceRangeStart ?? null,
    lineOnly ? null : options.storyAnchorMarginBottomPt ?? null,
    lineOnly ? null : options.storyAnchorFrames ?? null,
    lineOnly ? null : options.pageOpeningMargins
      ? [options.pageOpeningMargins.marginLeft, options.pageOpeningMargins.marginRight] : null,
    lineOnly ? null : anchorFrames ? [
      anchorFrames.page
        ? [
            anchorFrames.page.xPt,
            anchorFrames.page.yPt,
            anchorFrames.page.widthPt,
            anchorFrames.page.heightPt,
          ]
        : null,
      anchorFrames.margin
        ? [
            anchorFrames.margin.xPt,
            anchorFrames.margin.yPt,
            anchorFrames.margin.widthPt,
            anchorFrames.margin.heightPt,
          ]
        : null,
      anchorFrames.column
        ? [
            anchorFrames.column.xPt,
            anchorFrames.column.yPt,
            anchorFrames.column.widthPt,
            anchorFrames.column.heightPt,
          ]
        : null,
      anchorFrames.pageParity,
      anchorFrames.pageBandDistances
        ? [anchorFrames.pageBandDistances.headerPt, anchorFrames.pageBandDistances.footerPt]
        : null,
    ] : null,
    lineOnly || !hasAnchoredPayload ? null : JSON.stringify(options.anchorCellBounds ?? null),
    lineOnly || options.anchorCellBounds === undefined ? null
      : options.anchorCellContentHeightPt === null ? 'none' : options.anchorCellContentHeightPt ?? 0,
    lineOnly || options.anchorCellBounds === undefined ? null : options.anchorCellSplitRow === true,
    lineOnly || !hasCompleteTextBox || !options.acquireCompleteStory
      ? null : cache.objectIdentity(options.acquireCompleteStory),
    lineOnly || !hasAnchoredPayload ? null : options.headerWrapBand ?? null,
    lineOnly || !hasAnchoredPayload || !options.hostFlowPageTranslationPt
      ? null
      : [options.hostFlowPageTranslationPt.xPt, options.hostFlowPageTranslationPt.yPt,
        options.hostFlowPageTranslationPt.cellContentTopPt ?? null],
    lineOnly || !hasCompleteTextBox || options.hostPageFrames === undefined
      ? null
      : JSON.stringify(options.hostPageFrames),
  ])}`;
}

export function paragraphAcquisitionCacheKey(
  cache: ParagraphAcquisitionRuntimeCache,
  paragraph: ParagraphAcquisitionInput,
  options: ParagraphAcquisitionOptions,
  continuation?: Parameters<typeof measureParagraph>[5],
): string {
  return paragraphAcquisitionKey(cache, paragraph, options, continuation);
}

/**
 * Position-sensitive line breaking is limited to float/wrap exclusions and
 * self-owned anchor exclusions, which feed absolute line windows and pageH to
 * layoutLines. Line grids remain on the exact-position path conservatively,
 * since section/page-relative snapping must not inherit a partition measured
 * at another origin.
 * With none of these, measureParagraph uses startYPt and suppressed space-before
 * only to place its already-broken lines. maximumYPt/page-bottom fitting is
 * consumed by pagination after acquisition; it cannot alter this line partition.
 * The line key above retains the remaining measurement inputs; the exact
 * acquisition key retains the placement-only inputs as well.
 */
function lineBreakingDependsOnPosition(
  paragraph: ParagraphAcquisitionInput,
  options: ParagraphAcquisitionOptions,
  ownsAnchor = paragraph.runs.some(anchoredPayloadRun),
): boolean {
  return options.placement.wrap !== undefined
    || options.exclusions.length > 0
    || options.context.lineGrid.active
    || ownsAnchor;
}

/** Steps per point of an acquired start position (settledStart). */
const START_STEPS_PER_PT = 2 ** 30;

/**
 * The start position without the rounding of the sums that led to it.
 *
 * A keep-with-next look-ahead and the placement after it add the same line
 * heights in another order. Heights that are not dyadic fractions (measured
 * lines of served faces) then give starts that differ in their last bits, and
 * the exact key would lay the paragraph out again for each of them.
 *
 * The step cannot join two positions that differ in a text layout. Those
 * are sums of twips, eighths of a point (borders) and line advances: font
 * design units at half-point sizes, times a multiple in 240ths. For faces of
 * 1000 and 2048 units these are all multiples of 1/122,880,000 pt, more
 * than eight steps, while the rounding of a sum over a page is under a
 * hundredth of one. The settled start is both the key and the
 * position laid out, so a hit is what a fresh acquisition gives, whichever came
 * first. Only a paragraph whose lines do not depend on the position is
 * settled: contact with a float or a line grid is decided on the exact one.
 * A drawing that the final view omits decides nothing: the paragraph is placed
 * as it is without the drawing.
 */
function settledStart(
  paragraph: ParagraphAcquisitionInput,
  options: ParagraphAcquisitionOptions,
): ParagraphAcquisitionOptions {
  const { startYPt } = options.placement;
  const settled = Math.round(startYPt * START_STEPS_PER_PT) / START_STEPS_PER_PT;
  return settled === startYPt || lineBreakingDependsOnPosition(paragraph, options, paragraph.runs.some((run) => (
    anchoredPayloadRun(run) && !revisionIsOmitted('revision' in run ? run.revision?.kind : undefined, options.environment.showTrackedChanges))))
    ? options : { ...options, placement: { ...options.placement, startYPt: settled } };
}

/** Reapply the same cursor arithmetic as measureParagraph to immutable lines. */
function placeCachedLineBreaking(
  template: MeasuredParagraph,
  placement: MeasurementPlacement,
): MeasuredParagraph {
  let cursorPt = placement.startYPt
    + (placement.suppressSpaceBefore ? 0 : template.requestedSpaceBeforePt);
  const lines = template.lines.map((line) => {
    const placed = Object.freeze({ ...line, topYPt: cursorPt });
    cursorPt += line.advancePt;
    return placed;
  });
  return Object.freeze({
    ...template,
    lines: Object.freeze(lines),
    contentStartYPt: lines[0]!.topYPt,
    contentEndYPt: cursorPt,
    placement: Object.freeze({ ...placement }),
  });
}

type MeasuredLayoutSegment = LayoutLine['segments'][number];

function immutableMeasuredLayoutSegment(
  segment: MeasuredLayoutSegment,
): MeasuredLayoutSegment {
  const source = segment.src ? Object.freeze({ ...segment.src }) : undefined;
  if ('text' in segment) {
    return Object.freeze({
      ...segment,
      ...(source ? { src: source } : {}),
      ...(segment.shapedClusters ? {
        shapedClusters: Object.freeze(segment.shapedClusters.map((cluster) => Object.freeze({
          ...cluster,
          range: Object.freeze({ ...cluster.range }),
        }))),
      } : {}),
      ...(segment.selectedFaceInkBounds ? {
        selectedFaceInkBounds: Object.freeze({ ...segment.selectedFaceInkBounds }),
      } : {}),
      ...(segment.selectedFaceFontBox ? {
        selectedFaceFontBox: Object.freeze({ ...segment.selectedFaceFontBox }),
      } : {}),
      ...(segment.ruby ? { ruby: Object.freeze({ ...segment.ruby }) } : {}),
      ...(segment.border ? { border: Object.freeze({ ...segment.border }) } : {}),
      ...(segment.revision ? { revision: Object.freeze({ ...segment.revision }) } : {}),
      ...(segment.hyperlink ? { hyperlink: Object.freeze({ ...segment.hyperlink }) } : {}),
      ...(segment.seaBreaks ? {
        seaBreaks: Object.freeze([...segment.seaBreaks]),
      } : {}),
    });
  }
  if ('imagePath' in segment) {
    return Object.freeze({
      ...segment,
      ...(source ? { src: source } : {}),
      ...(segment.srcRect ? { srcRect: Object.freeze({ ...segment.srcRect }) } : {}),
      ...(segment.duotone ? { duotone: Object.freeze({ ...segment.duotone }) } : {}),
    });
  }
  if ('isTab' in segment) {
    return Object.freeze({
      ...segment,
      ...(source ? { src: source } : {}),
      ...(segment.ptab ? { ptab: Object.freeze({ ...segment.ptab }) } : {}),
    });
  }
  return Object.freeze({
    ...segment,
    ...(source ? { src: source } : {}),
  });
}

function immutableMeasuredLine(
  line: MeasuredParagraph['lines'][number],
): MeasuredParagraph['lines'][number] {
  return Object.freeze({
    ...line,
    layout: Object.freeze({
      ...line.layout,
      // LayoutLine predates retained acquisition and exposes a mutable array
      // type. The cached snapshot is intentionally runtime-immutable.
      segments: Object.freeze(
        line.layout.segments.map(immutableMeasuredLayoutSegment),
      ) as unknown as LayoutLine['segments'],
      ...(line.layout.consumedEnd ? {
        consumedEnd: Object.freeze({ ...line.layout.consumedEnd }),
      } : {}),
    }),
  });
}

/** @internal Acquires the measurement and retained layout as one final candidate. */
/** The paragraph without its carried anchor runs, one object per source
 * paragraph so the acquisition caches keep their identity. */
const carrierParagraphs = new WeakMap<ParagraphAcquisitionInput, ParagraphAcquisitionInput>();

/**
 * Note shapes carried by this paragraph (parser-model withNoteShapeHostParagraph):
 * trailing runs that take no part in its layout. The paragraph is acquired
 * without them, then each visible carried occurrence is placed against the
 * last line (or, for a mark-only paragraph, the paragraph mark's box) and
 * recorded with its drawing and a zero-size line placement at that anchor
 * point; it adds no line extent, anchor frame, exclusion, collision or line
 * metric to the flow.
 */
function withCarriedAnchors(
  acquired: AcquiredParagraphResult,
  paragraph: ParagraphAcquisitionInput,
  options: ParagraphAcquisitionOptions,
): AcquiredParagraphResult {
  const carriedFrom = paragraph.runs.length;
  const payloadsByOccurrence = new Map<string, Array<Readonly<{ run: AnchoredPayloadRun; runIndex: number }>>>();
  (paragraph.carriedAnchorRuns ?? []).forEach((run, carriedIndex) => {
    const runIndex = carriedFrom + carriedIndex;
    if (!anchoredPayloadRun(run)) return;
    const kind = (run as Readonly<{ revision?: Readonly<{ kind?: string }> }>).revision?.kind;
    if (revisionIsOmitted(kind, options.environment.showTrackedChanges)) return;
    const payloads = payloadsByOccurrence.get(run.anchorAcquisitionInput!.occurrenceId) ?? [];
    payloads.push({ run, runIndex });
    payloadsByOccurrence.set(run.anchorAcquisitionInput!.occurrenceId, payloads);
  });
  if (payloadsByOccurrence.size === 0) return acquired;
  const { layout, measured } = acquired;
  const lastLine = layout.lines.at(-1);
  const markBounds = layout.paragraphMark?.bounds;
  const hostLine: LineLayout | undefined = lastLine ?? (markBounds ? {
    range: { start: 0, end: 0 },
    bounds: markBounds,
    baselinePt: markBounds.yPt + markBounds.heightPt,
    advancePt: markBounds.heightPt,
    placements: [],
  } as unknown as LineLayout : undefined);
  if (!hostLine) return acquired;
  const hostEnd = hostLine.range.end;
  const drawings = [...layout.drawings];
  const textBoxes = [...layout.textBoxes];
  const drawingPlacements: ParagraphPlacement[] = [];
  const occurrenceIds: ReadonlySet<string> = new Set(payloadsByOccurrence.keys());
  // The carried runs read by index, after the paragraph's own.
  const withCarried = { ...paragraph, runs: [...paragraph.runs, ...(paragraph.carriedAnchorRuns ?? [])] } as ParagraphAcquisitionInput;
  for (const [occurrenceId, payloads] of payloadsByOccurrence) {
    const host: Extract<ParagraphPlacement, { kind: 'anchor-host' }> = {
      kind: 'anchor-host',
      range: { start: hostEnd, end: hostEnd },
      bounds: {
        xPt: hostLine.bounds.xPt + hostLine.bounds.widthPt, yPt: hostLine.bounds.yPt,
        widthPt: 0, heightPt: hostLine.bounds.heightPt,
      },
      baselinePt: hostLine.baselinePt,
      anchorOccurrenceId: occurrenceId,
    };
    const placed = acquireAnchorOccurrence(
      occurrenceId,
      payloads,
      [{ ...hostLine, placements: [...hostLine.placements, host] }],
      withCarried,
      options,
      measured.contentEndYPt - options.placement.startYPt,
      options.exclusions,
      [],
      options.anchorCollisions ?? [],
      [],
      occurrenceIds,
      options.placement.startYPt + (options.placement.suppressSpaceBefore ? 0 : measured.requestedSpaceBeforePt),
    );
    if (!placed?.drawing) continue;
    drawings.push(placed.drawing);
    textBoxes.push(...placed.textBoxes);
    // The drawing joins the line that publishes it with a zero-size
    // placement at its anchor point, so no line extent grows by it.
    drawingPlacements.push({
      kind: 'drawing', range: placed.hostRange, drawingId: placed.drawing.id,
      bounds: { ...host.bounds, widthPt: 0, heightPt: 0 }, advancePt: 0,
    });
  }
  const lines = lastLine && drawingPlacements.length > 0
    ? [...layout.lines.slice(0, -1), { ...lastLine, placements: [...lastLine.placements, ...drawingPlacements] }]
    : layout.lines;
  return Object.freeze({
    measured,
    layout: Object.freeze({ ...layout, lines, drawings, textBoxes }),
  });
}

/** Work counter of ParagraphPlacement.noWrapMaximumWidthPt, for its test:
 * the wrapped layouts run to decide whether a paragraph fits. */
export const noWrapMaximumWork = { wrappedLayouts: 0 };

export function acquireParagraphResult(
  paragraph: ParagraphAcquisitionInput,
  options: ParagraphAcquisitionOptions,
  continuation?: Parameters<typeof measureParagraph>[5],
): AcquiredParagraphResult {
  const noWrapMaximumWidthPt = options.placement.noWrapMaximumWidthPt;
  if (noWrapMaximumWidthPt !== undefined) {
    // ParagraphPlacement.noWrapMaximumWidthPt: unbroken when the paragraph
    // fits a band of the maximum, else broken in that band.
    const { noWrapMaximumWidthPt: _maximum, ...placement } = options.placement;
    const unbroken = acquireParagraphResult(paragraph, { ...options, placement }, continuation);
    if (!placement.noWrap || !Number.isFinite(noWrapMaximumWidthPt)) return unbroken;
    // No second layout for a paragraph that surely fits the band. A line
    // set from the start edge needs its end, measured from that edge, and the
    // end indent (numbering marker and tabs are in that measure). Any other
    // line needs at most its box and the paragraph's positive indents; a
    // numbering marker there is left to the line breaker.
    const { context } = options;
    const endIndentPt = Math.max(0, context.baseRtl ? context.physicalIndentLeftPt : context.physicalIndentRightPt);
    const fromStartEdge = !context.baseRtl
      && (context.isJustified || paragraph.alignment == null
        || paragraph.alignment === 'left' || paragraph.alignment === 'start');
    const neededPt = (line: LineLayout) => fromStartEdge
      ? line.bounds.xPt + line.bounds.widthPt - placement.paragraphXPt + endIndentPt
      : paragraph.numbering ? Number.POSITIVE_INFINITY
        : line.bounds.widthPt + Math.max(0, context.physicalIndentLeftPt) + Math.max(0, context.physicalIndentRightPt)
          + Math.max(0, context.firstIndentPt);
    if (!unbroken.layout.lines.some((line) => neededPt(line) > noWrapMaximumWidthPt + 1e-6)) return unbroken;
    // Otherwise the ordinary line breaker decides, with the paragraph's
    // indents, marker and tabs. The paragraph fits when setting it in the
    // band changes neither the number of its lines nor makes one of them
    // shorter: a tab that the band's end holds back shortens its line
    // without breaking it, and that line is then set as the band sets it.
    noWrapMaximumWork.wrappedLayouts += 1;
    const { noWrap: _noWrap, ...wrapped } = placement;
    const broken = acquireParagraphResult(paragraph, {
      ...options, placement: { ...wrapped, availableWidthPt: noWrapMaximumWidthPt },
    }, continuation);
    return broken.layout.lines.length === unbroken.layout.lines.length
      && !broken.layout.lines.some((line, index) =>
        line.bounds.widthPt < unbroken.layout.lines[index]!.bounds.widthPt - 1e-6)
      ? unbroken : broken;
  }
  if (paragraph.carriedAnchorRuns?.length) {
    let carrier = carrierParagraphs.get(paragraph);
    if (!carrier) {
      const { carriedAnchorRuns: _carried, ...rest } = paragraph;
      carrier = Object.freeze(rest) as ParagraphAcquisitionInput;
      carrierParagraphs.set(paragraph, carrier);
    }
    const { carriedNoteMarginBottomPt, ...carrierOptions } = options;
    const acquired = acquireParagraphResult(carrier, carrierOptions, continuation);
    const placed = withCarriedAnchors(acquired, paragraph, options);
    if (carriedNoteMarginBottomPt === undefined || !paragraph.carriedAnchorRuns.some((run) =>
      anchoredPayloadRun(run) && usesCarriedNoteMargin(run.anchorAcquisitionInput))) return placed;
    return Object.freeze({
      ...placed,
      layoutWithCarriedNoteMarginBottom: (marginBottomPt: number) => withCarriedAnchors(
        acquired, paragraph, { ...options, carriedNoteMarginBottomPt: marginBottomPt },
      ).layout,
    });
  }
  paragraph = fitInlineUnwrappedTextBoxes(
    withReferenceResults(paragraph, options.environment.layoutServices), options);
  options = settledStart(paragraph, options);
  const cache = options.environment.layoutServices
    ? paragraphAcquisitionCacheOf(options.environment.layoutServices)
    : undefined;
  const cacheKey = cache
    ? paragraphAcquisitionCacheKey(cache, paragraph, options, continuation)
    : undefined;
  const cached = cacheKey === undefined
    ? undefined
    : cache!.get(paragraph, cacheKey) as AcquiredParagraphResult | undefined;
  if (cached) return cached;
  cache?.noteMiss();
  // Only a miss of the document's own cache asks the realm's, and it is
  // charged as a measurement: the work limits see the same document whether or
  // not another one measured the paragraph before.
  const reload = cache && !continuation
    ? reloadParagraphSessionOf(options.environment.layoutServices?.text) : undefined;
  const dependsOnPosition = reload !== undefined && lineBreakingDependsOnPosition(paragraph, options);
  const reused = reload?.find(paragraph, options, dependsOnPosition);
  if (reused?.placed) {
    cache!.set(paragraph, cacheKey!, reused.placed);
    return reused.placed;
  }
  // Defer the second serialization until the exact placement misses. The
  // first eligible miss must still retain a template: pagination may next
  // acquire that paragraph at a different Y during convergence.
  const reusableLineKey = !lineBreakingDependsOnPosition(paragraph, options)
    && cache
    ? paragraphAcquisitionKey(cache, paragraph, options, continuation, true)
    : undefined;
  let lineTemplate = reusableLineKey === undefined
    ? undefined
    : cache!.getLineBreaking(paragraph, reusableLineKey) as MeasuredParagraph | undefined;
  if (!lineTemplate && reusableLineKey !== undefined && reused?.lines) {
    lineTemplate = reused.lines;
    cache!.setLineBreaking(paragraph, reusableLineKey, lineTemplate);
  }
  const externallyOwnedOccurrenceIds = externalExclusionOccurrenceIds(options.exclusions);
  const occurrenceIds = new Set(paragraph.runs.flatMap((run) =>
    anchoredPayloadRun(run) ? [run.anchorAcquisitionInput!.occurrenceId] : []));
  const anchorsPayload = occurrenceIds.size > 0;
  for (const occurrenceId of externallyOwnedOccurrenceIds) occurrenceIds.delete(occurrenceId);
  const occurrenceCapacity = occurrenceIds.size;
  const ownsUnresolvedFloatFrame = occurrenceCapacity > 0 && options.exclusions.length === 0
    && options.placement.wrap === undefined;
  const initialOwnedExclusions: readonly WrapExclusion[] = Object.freeze([]);
  const initialExclusions = mergeParagraphExclusions(
    options.exclusions,
    initialOwnedExclusions,
  );
  const numberingPlan = continuation || options.continuesFromPrevious
    ? undefined : retainedNumberingPlan(paragraph, options.context, options);
  // A context without retained geometry (a text-box paragraph) breaks its
  // first line at the same resolved body offset it is placed at, with the
  // admission of applyNumberingBodyOffset (numbering-marker.ts).
  const resolvesBodyOffset = numberingPlan !== undefined && !options.context.numberingMarkerGeometry
    && (paragraph.numbering?.text !== '' || paragraph.numbering?.picBulletImagePath != null)
    && (!options.context.baseRtl
      || ((paragraph.numbering?.suff || 'tab') === 'tab' && paragraph.indentFirst < 0));
  const acquisitionOptions = numberingPlan && !options.context.numberingMarkerGeometry
    ? { ...options, context: {
        ...options.context,
        numberingMarkerGeometry: numberingPlan,
        ...(resolvesBodyOffset ? { firstIndentPt: numberingPlan.bodyOffsetPt } : {}),
      } }
    : options;
  const numberingFirstLine = numberingPlan
    ? numberingFirstLineWindow(paragraph, acquisitionOptions.context, acquisitionOptions, ownsUnresolvedFloatFrame)
    : undefined;
  const markerPositionPt = numberingPlan ? numberingMarkerPositionPt(paragraph, options.environment) : 0;
  const measureInPlacement = (placement: MeasurementPlacement) => measureParagraph(
    paragraph,
    acquisitionOptions.context,
    placement,
    options.measurer,
    {
      ...options.environment,
      paragraphMarkShapeInput: paragraph.paragraphMarkShapeInput,
      ...(options.anchorFrames?.margin ? { horizontalRuleReferenceWidthPt: options.anchorFrames.margin.widthPt } : {}),
      ...(numberingPlan?.lineBox && numberingPlan.markerText ? {
        firstLineNumberingMarkerBox: numberingPlan.lineBox,
      } : {}),
      ...(numberingFirstLine ? { numberingFirstLine } : {}),
      ...(markerPositionPt === 0 ? {} : { numberingMarkerPositionPt: markerPositionPt }),
      ...(numberingPlan?.markerText && numberingPlan.lineBox ? {
        markOnlyTextMarkerAscentPt: numberingPlan.lineBox.ascentPt,
      } : {}),
      ...(paragraph.numbering?.picBulletImagePath ? {
        // The top of the picture that the marker placement below paints.
        firstLinePictureMarkerHeightPt: (paragraph.numbering.picBulletHeightPt
          ?? paragraph.numberingMarkerShapeInput?.fontSizePt ?? Number.NaN) + markerPositionPt,
      } : {}),
    },
    continuation,
  );
  const measureWithExclusions = (
    exclusions: readonly WrapExclusion[],
    observeBand?: (topPt: number, heightPt: number, moved: boolean) => void,
  ) => {
    const placement = measurementPlacement(options, exclusions, observeBand);
    return exclusions.length > 0 && placement.keepsLinesInStrip && !continuation
      && compatOf(options.environment).squareWrapGap === 'sole'
      ? measureInPictureStrips(placement, compatOf(options.environment).spaceBeforeFollowsFloatPush, measureInPlacement, observeBand)
      : measureInPlacement(placement);
  };
  const lineRelativeOccurrenceIds = new Set(occurrenceIds.size === 0 ? [] : paragraph.runs.flatMap((run) => {
    if (!anchoredPayloadRun(run)) return [];
    const input = run.anchorAcquisitionInput!;
    return occurrenceIds.has(input.occurrenceId)
      && input.vertical.relativeFrom === 'line'
      && !input.simplePosition.enabled
      && ['square', 'tight', 'through', 'topAndBottom'].includes(input.wrap.kind)
      ? [input.occurrenceId] : [];
  }));
  let lineReferences: ReadonlyMap<string, AnchorLineReference> | undefined;
  type Pass = Readonly<{
    measured: MeasuredParagraph;
    layout: ParagraphLayout;
    ownedExclusions: readonly WrapExclusion[];
    state: string;
  }>;
  // WORD_MODE14_TIGHT_ANCHOR_LINE_REWRAP: decided once from the pass that laid
  // every host line out without its own objects.
  let anchorLineExemptions: ReadonlyMap<string, number> | undefined;
  // AnchorReflowMoves: the drawings a table has moved so far, where the
  // last pass left them; the last completed pass with every drawing's
  // place; whether the pass being run is the hold pass; and whether a pass
  // is running (an error from inside a pass is not the passes not ending).
  let heldMoves: AnchorReflowMoves['held'] = new Map();
  // Whether the external exclusions hold one of an upright block table
  // (`word-vertical-section-upright-block-table`: vertical page frames only).
  const besideUprightTable = options.environment.verticalPageFrame === true
    && options.exclusions.some((exclusion) => exclusion.bandStartInclusive === true);
  let lastPass: Readonly<{ pass: Pass; placed: AnchorReflowMoves['placed'] }> | undefined;
  let holdPass = false;
  let passRunning = false;
  let reflowPass!: (previous: Pass | null) => Pass;
  try {
    const converged = (): Pass => convergeExactState<Pass>({
      seedState: exclusionSetState(initialExclusions),
      step: reflowPass = (previous) => {
        passRunning = true;
        // A paragraph that anchors nothing places no drawing: its first
        // pass leaves the exclusions it was laid out against. Only a body
        // paragraph of a section that lays block tables out upright
        // (`uprightTables`) resolves its drawings with the table moves and
        // the hold pass; every other acquisition keeps the exact-state
        // convergence alone and fails closed when it does not end.
        const anchorReflowMoves: AnchorReflowMoves | undefined = anchorsPayload && options.uprightTables
          ? { held: heldMoves, exact: holdPass, placed: new Map() } : undefined;
        const effectiveExclusions = mergeParagraphExclusions(
          options.exclusions,
          previous?.ownedExclusions ?? initialOwnedExclusions,
        );
        const measured = lineTemplate
          ? placeCachedLineBreaking(lineTemplate, options.placement)
          : measureWithExclusions(effectiveExclusions);
        const projectionOptions = (anchorLineExemptions && anchorLineExemptions.size > 0) || anchorReflowMoves
          || besideUprightTable
          ? {
              ...acquisitionOptions,
              ...(anchorLineExemptions && anchorLineExemptions.size > 0 ? { anchorLineExemptions } : {}),
              ...(anchorReflowMoves ? { anchorReflowMoves } : {}),
              ...(besideUprightTable ? { uprightTableWrapExclusions: effectiveExclusions } : {}),
            }
          : acquisitionOptions;
        let layout = projectAcquiredParagraph(
          paragraph, projectionOptions, measured, lineReferences,
        );
        if (lineReferences === undefined && lineRelativeOccurrenceIds.size > 0) {
          // ECMA-376 Part 1 §§20.4.2.11–12, 20.4.3.5: positionV's line
          // frame belongs to the line containing the anchor character. Its own
          // wrap cannot supply that frame: doing so feeds the output of wrap
          // back into its input. Acquire each reference without that occurrence,
          // preserving external exclusions and the other objects' seed geometry,
          // then retain it for this acquisition, independently of the final host.
          // This counterfactual step is library solver policy.
          // Counterfactual work has its own size-weighted aggregate budget;
          // neither cache misses nor the convergence-pass guard bound this loop.
          // Projections here acquire only lines, never drawing/textbox stories.
          const referenceWork = createParagraphAnchorReferenceWorkBudget(paragraph, layoutLimitScaleOf(options.environment.layoutServices));
          const seedOwned = canonicalOwnedExclusions(layout, occurrenceIds);
          const hostReferences = (lines: ParagraphLayout['lines']) => {
            const references = new Map<string, AnchorLineReference>();
            lines.forEach((line, index) => {
              for (const placement of line.placements) {
                if (placement.kind === 'anchor-host' && placement.anchorOccurrenceId
                  && !references.has(placement.anchorOccurrenceId)) {
                  references.set(placement.anchorOccurrenceId, { bounds: line.bounds, firstLine: index === 0 });
                }
              }
            });
            return references;
          };
          const initialReferences = hostReferences(layout.lines);
          let sharedReferences = initialReferences;
          let queriedBottomPt = Number.NEGATIVE_INFINITY;
          let sharedQueriesUnshifted = true;
          // Measure all seed objects together once. Share only when every wrap
          // query succeeds at its input Y: there is then no vertical search whose
          // intermediate probes/events must also be proved independent. An object
          // strictly below every queried band cannot affect those same queries
          // when removed. All other objects' exclusions remain in that reference.
          // A moved query conservatively uses individual budgeted measurements.
          if (seedOwned.length > 1) {
            const sharedExclusions = mergeParagraphExclusions(options.exclusions, seedOwned);
            referenceWork.charge(sharedExclusions);
            const sharedMeasured = measureWithExclusions(sharedExclusions, (topPt, heightPt, moved) => {
              sharedQueriesUnshifted &&= !moved;
              // Round the exact binary sum upward: strict separation must
              // never discard a tight-wrap top-edge touch through rounding.
              const bottomPt = exactRationalToNumberUp(addExactRational(
                exactRationalFromNumber(topPt), exactRationalFromNumber(heightPt),
              ));
              queriedBottomPt = Math.max(queriedBottomPt, bottomPt);
            });
            sharedReferences = hostReferences(projectAcquiredParagraphLines(
              paragraph, acquisitionOptions, sharedMeasured,
            ).lines);
          }
          const seedByOccurrence = new Map(seedOwned.map((exclusion) =>
            [exclusion.anchorOccurrenceId, exclusion]));
          const references = new Map<string, AnchorLineReference>();
          let measuredOtherObjects = false;
          for (const occurrenceId of lineRelativeOccurrenceIds) {
            const own = seedByOccurrence.get(occurrenceId);
            let reference: AnchorLineReference | undefined;
            // Check padded bounds and authored contour; either can extend
            // higher. Equality stays on the independent-measurement path.
            if (seedOwned.length > 1 && (!own || (
              sharedQueriesUnshifted && own.bounds.yPt > queriedBottomPt
              && own.polygon.every((point) => point.yPt > queriedBottomPt)
            ))) {
              reference = sharedReferences.get(occurrenceId);
              measuredOtherObjects = true;
            } else {
              const otherOwned = seedOwned.filter((exclusion) =>
                exclusion.anchorOccurrenceId !== occurrenceId);
              measuredOtherObjects ||= otherOwned.length > 0;
              if (otherOwned.length === 0) {
                reference = initialReferences.get(occurrenceId);
              } else {
                const exclusions = mergeParagraphExclusions(options.exclusions, otherOwned);
                referenceWork.charge(exclusions);
                reference = hostReferences(projectAcquiredParagraphLines(paragraph, acquisitionOptions,
                  measureWithExclusions(exclusions)).lines).get(occurrenceId);
              }
            }
            if (reference) references.set(occurrenceId, reference);
          }
          lineReferences = references;
          // WORD_LINE_ANCHOR_HOST_LINE_WRAPS: retaining the pre-wrap reference
          // does not exempt the host line from its own exclusion, including
          // padding-only overlap. Evidence and measurement limits live in
          // anchor-compatibility.ts. The separate mode-14 tight exception belongs
          // at anchorLineExemptions below, not in reference acquisition.
          if (measuredOtherObjects) {
            layout = projectAcquiredParagraph(
              paragraph, projectionOptions, measured, lineReferences,
            );
          }
        }
        const ownedExclusions = canonicalOwnedExclusions(layout, occurrenceIds);
        if (anchorLineExemptions === undefined) {
          anchorLineExemptions = wordMode14AnchorLineExemptions(
            paragraph,
            options,
            layout,
            ownedExclusions,
          );
        }
        const nextEffectiveExclusions = mergeParagraphExclusions(
          options.exclusions,
          ownedExclusions,
        );
        const state = exclusionSetState(nextEffectiveExclusions);
        if (exclusionSetState(layout.exclusions) !== state) {
          throw new Error('Paragraph retained exclusions differ from the measured exclusion authority');
        }
        const pass = Object.freeze({ measured, layout, ownedExclusions, state });
        if (anchorReflowMoves && !holdPass) {
          let held: Map<string, Readonly<{ xPt: number; yPt: number }>> | undefined;
          for (const [occurrenceId, place] of anchorReflowMoves.placed) {
            if (place.moved) (held ??= new Map(heldMoves)).set(occurrenceId, place);
          }
          if (held) heldMoves = held;
          lastPass = { pass, placed: anchorReflowMoves.placed };
        }
        passRunning = false;
        return pass;
      },
      stateOf: (pass) => pass.state,
      // Operational fail-closed resource guard. The exact-state/cycle checks
      // establish correctness; this budget prevents an all-distinct malicious
      // geometry orbit from consuming unbounded work.
      limit: 16,
    }).value;
    let result: Pass;
    try {
      result = converged();
    } catch (error) {
      if (!(error instanceof ExactConvergenceError) || passRunning || !lastPass) throw error;
      // The hold pass (AnchorReflowMoves).
      holdPass = true;
      heldMoves = lastPass.placed;
      result = reflowPass(lastPass.pass);
    }
    // A cache hit may cross convergence passes. Retain an immutable measurement
    // envelope without recursively freezing caller-owned capabilities such as
    // the wrap oracle referenced by placement.
    const immutableMeasured: MeasuredParagraph = lineTemplate
      ? result.measured
      : Object.freeze({
          ...result.measured,
          lines: Object.freeze(result.measured.lines.map(immutableMeasuredLine)),
          placement: Object.freeze({ ...result.measured.placement }),
        });
    const acquired = Object.freeze({ measured: immutableMeasured, layout: result.layout });
    if (cacheKey !== undefined) cache!.set(paragraph, cacheKey, acquired);
    if (reusableLineKey !== undefined && !lineTemplate && !immutableMeasured.markOnly) {
      cache!.setLineBreaking(paragraph, reusableLineKey, immutableMeasured);
    }
    reload?.record(paragraph, options, dependsOnPosition, reused?.handle,
      lineTemplate || immutableMeasured.markOnly || dependsOnPosition ? undefined : immutableMeasured, acquired);
    return acquired;
  } catch (error) {
    if (error instanceof ExactConvergenceError) {
      throw new ParagraphAnchorReflowNonConvergenceError(
        error.reason,
        error.states,
        occurrenceCapacity,
      );
    }
    throw error;
  }
}

export function acquireParagraphLayout(
  paragraph: ParagraphAcquisitionInput,
  options: ParagraphAcquisitionOptions,
): ParagraphLayout {
  return acquireParagraphResult(paragraph, options).layout;
}

export interface RetainedFrameGroupAcquisition {
  readonly box: Readonly<{
    bounds: LayoutRect;
    exclusionBounds: LayoutRect;
    exclusionId: string;
  }>;
  readonly members: readonly Readonly<{
    paragraph: ParagraphLayoutSource;
    fragment: ParagraphLayout;
    source: SourceRef;
  }>[];
}

export interface RetainedFrameGroupOptions {
  readonly contexts: readonly ParagraphLayoutContext[];
  readonly inputs: readonly ParagraphAcquisitionInput[];
  readonly borderEdges: readonly (ParagraphBorderEdges | undefined)[];
  readonly borderExtentsPt: readonly number[];
  readonly measurer: TextMeasurer;
  readonly environment: ParagraphMeasurementEnvironment;
  readonly containerShading?: string | null;
  readonly anchorFrames: NonNullable<ParagraphAcquisitionOptions['anchorFrames']>;
  readonly pageOpeningMargins?: ParagraphAcquisitionOptions['pageOpeningMargins'];
  /** C1 still owns legacy frame placement in renderer. This point-space seam
   * lets retained acquisition choose final content geometry without depending
   * on display scale or renderer state. */
  readonly maximumWidthPt: number;
  /** Identity of the owning measurement state. Acquisitions cannot outlive or
   * leak across the session whose resource/font facts produced their geometry. */
  readonly acquisitionSession: object;
  readonly placementSignature: string;
  /** Owning story of the grouped paragraphs; `sourceIndices` are paths in its
   * root block list. Defaults to the main body. */
  readonly story?: Readonly<{ story: SourceRef['story']; storyInstance: string }>;
  readonly place: (
    contentWidthPt: number,
    contentHeightPt: number,
  ) => Readonly<{ bounds: LayoutRect; exclusionBounds: LayoutRect }>;
}

// A frame session retains complete descendant layouts under one stable bidi
// provider. Changing the provider requires a fresh pagination/layout session;
// local paragraph/memo invalidation does not revise retained frame groups.
const retainedFrameGroupCache = new WeakMap<object, Map<string, RetainedFrameGroupAcquisition>>();
// The member-derived part of a frame acquisition key, fingerprinted once per
// set of member arrays and interned per session: every member of a long
// frame group asks for the same group, and re-serialising all members on
// each ask made a group of n members cost O(n^2).
const retainedFrameMemberKeys = new WeakMap<object, Readonly<{
  session: object;
  inputs: RetainedFrameGroupOptions['inputs'];
  borderEdges: RetainedFrameGroupOptions['borderEdges'];
  borderExtentsPt: RetainedFrameGroupOptions['borderExtentsPt'];
  key: number;
}>>();
const retainedFrameMemberKeyIds = new WeakMap<object, Map<string, number>>();

function retainedFrameMemberKey(options: RetainedFrameGroupOptions): number {
  const known = retainedFrameMemberKeys.get(options.contexts);
  if (
    known
    && known.session === options.acquisitionSession
    && known.inputs === options.inputs
    && known.borderEdges === options.borderEdges
    && known.borderExtentsPt === options.borderExtentsPt
  ) return known.key;
  const fingerprint = stableFingerprint('w:frame-members', [
    frameFingerprintValue(options.contexts),
    frameFingerprintValue(options.inputs),
    frameFingerprintValue(options.borderEdges),
    frameFingerprintValue(options.borderExtentsPt),
  ]);
  let ids = retainedFrameMemberKeyIds.get(options.acquisitionSession);
  if (!ids) {
    ids = new Map();
    retainedFrameMemberKeyIds.set(options.acquisitionSession, ids);
  }
  let key = ids.get(fingerprint);
  if (key === undefined) {
    key = ids.size;
    ids.set(fingerprint, key);
  }
  retainedFrameMemberKeys.set(options.contexts, Object.freeze({
    session: options.acquisitionSession,
    inputs: options.inputs,
    borderEdges: options.borderEdges,
    borderExtentsPt: options.borderExtentsPt,
    key,
  }));
  return key;
}

function frameFingerprintValue(value: unknown): unknown {
  if (value === undefined) return null;
  if (value instanceof Date) return { date: value.toISOString() };
  if (value instanceof Set) return {
    set: [...value].map(frameFingerprintValue)
      .sort((left, right) => JSON.stringify(left).localeCompare(JSON.stringify(right))),
  };
  if (value instanceof Map) return {
    map: [...value.entries()].map(([key, item]) => [
      frameFingerprintValue(key),
      frameFingerprintValue(item),
    ]).sort((left, right) => JSON.stringify(left[0]).localeCompare(JSON.stringify(right[0]))),
  };
  if (Array.isArray(value)) return value.map(frameFingerprintValue);
  if (value && typeof value === 'object') {
    return Object.fromEntries(Object.entries(value).map(([key, item]) => [
      key,
      frameFingerprintValue(item),
    ]));
  }
  return value;
}

/** Acquire a complete adjacent frame group into immutable final-width layouts. */
export function acquireRetainedFrameGroup(
  group: BodyFrameGroup,
  options: RetainedFrameGroupOptions,
): RetainedFrameGroupAcquisition {
  if (
    options.contexts.length !== group.members.length
    || options.inputs.length !== group.members.length
    || options.borderEdges.length !== group.members.length
    || options.borderExtentsPt.length !== group.members.length
  ) throw new Error('Frame acquisition metadata must align with every group member');
  if (!Number.isFinite(options.maximumWidthPt) || options.maximumWidthPt < 0) {
    throw new RangeError('Frame maximumWidthPt must be finite and non-negative');
  }
  let cache = retainedFrameGroupCache.get(options.acquisitionSession);
  if (!cache) {
    cache = new Map();
    retainedFrameGroupCache.set(options.acquisitionSession, cache);
  }
  const owner = options.story ?? { story: 'body' as const, storyInstance: 'body' };
  const framePrefix = owner.story === 'body'
    ? 'body-frame'
    : `${owner.story}:${owner.storyInstance}:frame`;
  const cacheKey = stableFingerprint('w:frame-acquisition', [
    owner.story,
    owner.storyInstance,
    group.id,
    options.placementSignature,
    options.maximumWidthPt,
    options.environment.pageIndex,
    options.environment.totalPages,
    options.environment.displayPageNumber ?? null,
    options.environment.pageNumberFormat ?? null,
    options.environment.currentDateMs ?? null,
    (options.environment.layoutServices && referenceResultsOf(options.environment.layoutServices)) ?? null,
    options.environment.documentHasEastAsianText,
    options.environment.layoutServices?.text.fingerprint ?? null,
    options.environment.layoutServices?.images.fingerprint ?? null,
    options.environment.layoutServices?.math.fingerprint ?? null,
    options.environment.layoutServices?.verticalGlyphFingerprint ?? null,
    retainedFrameMemberKey(options),
    options.containerShading ?? null,
    frameFingerprintValue(options.anchorFrames),
    frameFingerprintValue(options.pageOpeningMargins ?? null),
  ]);
  const cached = cache.get(cacheKey);
  if (cached) return cached;
  const fp = group.framePr;
  // WORD_FRAME_ZERO_WIDTH_AUTOMATIC: an authored w="0" is automatic width.
  const authoredWidthPt = wordFrameAuthoredWidthPt(fp);
  const finalWidthPt = authoredWidthPt != null
    ? Math.max(0, authoredWidthPt)
    : Math.max(0, ...group.members.map((paragraph, index) =>
        measureParagraphIntrinsicWidth(
          paragraph,
          options.contexts[index]!,
          options.maximumWidthPt,
          options.measurer,
          options.environment,
          retainedNumberingPlan(
            options.inputs[index]!,
            options.contexts[index]!,
            options,
          ),
        )));
  const layoutWidthPt = Math.max(1, finalWidthPt);

  const acquireLocalStack = (): Readonly<{
    heightPt: number;
    members: RetainedFrameGroupAcquisition['members'];
  }> => {
    let wrapRegistry = createParagraphWrapRegistry(`${framePrefix}:${group.id}`);
    let cursorPt = 0;
    let previous: ParagraphLayoutSource | null = null;
    let previousAfterPt = 0;
    let previousBorderExtentPt = 0;
    const retained: Array<RetainedFrameGroupAcquisition['members'][number]> = [];
    group.members.forEach((paragraph, memberIndex) => {
      const context = options.contexts[memberIndex]!;
      const gapPt = Math.max(
        paragraphGapPt(previous, paragraph, previousAfterPt, context.spaceBeforePt,
          paragraphGapFoldOf(compatOf(options.environment))),
        previousBorderExtentPt,
      );
      const placement = {
        startYPt: cursorPt + gapPt,
        paragraphXPt: 0,
        availableWidthPt: layoutWidthPt,
        maximumYPt: Number.POSITIVE_INFINITY,
        suppressSpaceBefore: true,
      };
      const borderExtentPt = options.borderExtentsPt[memberIndex] ?? 0;
      const source: SourceRef = {
        story: owner.story,
        storyInstance: owner.storyInstance,
        path: [group.sourceIndices[memberIndex]!],
      };
      const acquired = acquireParagraphResult(
        options.inputs[memberIndex]!,
        {
          id: `${framePrefix}:${group.id}:${memberIndex}`,
          source,
          flowDomainId: `${framePrefix}:${group.id}`,
          ordinaryFlow: false,
          context,
          placement,
          measurer: options.measurer,
          // `word-lowered-drop-cap-box`: only a drop cap keeps its authored
          // line count/height when its glyph is lowered. Ordinary frames keep
          // positioned ink in their line boxes.
          environment: {
            ...options.environment,
            positionExtendsLineBox: wordFramePositionExtendsLineBox(group.framePr.dropCap),
          },
          exclusions: wrapRegistry.exclusions,
          anchorCollisions: wrapRegistry.collisions,
          containerShading: options.containerShading,
          paragraphBorderEdges: options.borderEdges[memberIndex],
          frameGroupMember: true,
          trailingExtentPt: Math.max(context.spaceAfterPt, borderExtentPt),
          anchorFrames: options.anchorFrames,
          ...(options.pageOpeningMargins ? { pageOpeningMargins: options.pageOpeningMargins } : {}),
        },
      );
      const { measured, layout: fragment } = acquired;
      wrapRegistry = commitParagraphWrapRegistry(wrapRegistry, fragment);
      retained.push({ paragraph, fragment, source });
      cursorPt = measured.contentEndYPt;
      previous = paragraph;
      previousAfterPt = measured.requestedSpaceAfterPt;
      previousBorderExtentPt = borderExtentPt;
    });
    return {
      heightPt: Math.max(
        0,
        cursorPt + Math.max(previousAfterPt, previousBorderExtentPt),
      ),
      members: retained,
    };
  };

  const local = acquireLocalStack();
  const placed = options.place(finalWidthPt, local.heightPt);
  const members = Object.freeze(local.members.map((member) => {
    const translated = translateParagraphLayout(member.fragment, {
      xPt: placed.bounds.xPt,
      yPt: placed.bounds.yPt,
    });
    const laidOut = layoutParagraph(fp.hRule === 'exact' && fp.h != null
      ? { ...translated, clipBounds: placed.bounds }
      : translated);
    // w:framePr box height remains retained geometry, but a positioned frame
    // contributes no block advance to the ordinary paragraph flow that anchors it.
    const fragment = Object.freeze({ ...laidOut, advancePt: 0 });
    return Object.freeze({ ...member, fragment });
  }));
  const acquired = Object.freeze({
    box: Object.freeze({
      bounds: placed.bounds,
      exclusionBounds: placed.exclusionBounds,
      exclusionId: `frame:${group.id}`,
    }),
    members,
  });
  cache.set(cacheKey, acquired);
  return acquired;
}

/** Projects an already-acquired line partition without measuring a second time. */
type InlineDrawingPlacement = Extract<ParagraphPlacement, { kind: 'drawing' }> & { readonly sourceRunIndex: number };

let inlineDrawingOwnershipProbe: ((visit: 'line' | 'placement' | 'owned') => void) | undefined;

/** Internal module test seam; it is intentionally not re-exported by the
 * package root. Observes the lines, placements and owned inline drawings a
 * paragraph fragment visits to acquire its inline drawings. */
export function __test_observeInlineDrawingOwnership(
  probe: ((visit: 'line' | 'placement' | 'owned') => void) | undefined,
): void {
  inlineDrawingOwnershipProbe = probe;
}

export function paragraphLayoutFromMeasurement(
  paragraph: ParagraphAcquisitionInput, options: ParagraphAcquisitionOptions,
  measured: MeasuredParagraph,
): ParagraphLayout {
  return projectAcquiredParagraph(paragraph, options, measured);
}

function projectAcquiredParagraphLines(
  paragraph: ParagraphAcquisitionInput,
  options: ParagraphAcquisitionOptions,
  measured: MeasuredParagraph,
) {
  const planningContext = options.continuesFromPrevious
    ? { ...options.context, firstIndentPt: 0 }
    : options.context;
  const paragraphXPt = options.placement.paragraphXPt + planningContext.physicalIndentLeftPt;
  const rightGridAdjustmentPt = paragraphGridRightAdjustmentPt(
    planningContext,
    options.placement.availableWidthPt,
  );
  const availableWidthPt = options.placement.availableWidthPt
    - planningContext.physicalIndentLeftPt
    - planningContext.physicalIndentRightPt
    - rightGridAdjustmentPt;
  const occurrences = logicalOccurrenceMap(paragraph, measured, options.environment.showTrackedChanges);
  const numberingPlan = options.continuesFromPrevious
    ? undefined
    : retainedNumberingPlan(paragraph, planningContext, options);
  let lines = planMeasuredLines(
    measured, paragraph, paragraphXPt, availableWidthPt, options.source, options.id, planningContext,
    occurrences, numberingPlan, options.environment.layoutServices?.text,
    options.environment.verticalGlyphMeasurement,
    options.environment,
    compatOf(options.environment),
    options.environment.paragraphMarkShapeInput,
    uprightResourceOrientation(
      options.environment.verticalPageFrame,
      options.environment.pageWritingMode,
    ),
    options.environment.verticalPageFrame === true && options.environment.pageWritingMode === 'vertical-lr',
    underlinesOverSide(options.environment),
    options.uprightTableWrapExclusions,
    wordAutoMultipleOverhangScope(paragraph, options),
    options.placement.noWrap === true,
  );
  if (options.sourceRangeStart !== undefined) {
    lines = rebaseMeasuredLineRanges(lines, options.sourceRangeStart);
  }
  lines = attachBarTabRules(
    lines,
    options.placement.paragraphXPt,
    options.placement.availableWidthPt,
    planningContext.baseRtl,
    planningContext.tabStops,
  );
  if (
    numberingPlan
    && measured.markOnly
    && lines.length === 0
    && (numberingPlan.markerText !== '' || paragraph.numbering?.picBulletImagePath)
  ) {
    lines = [numberingMarkerHostLine(
      measured,
      paragraph,
      paragraphXPt,
      availableWidthPt,
      planningContext,
    )];
  }
  return { lines, planningContext, paragraphXPt, availableWidthPt, occurrences, numberingPlan };
}

function projectAcquiredParagraph(
  paragraph: ParagraphAcquisitionInput,
  options: ParagraphAcquisitionOptions,
  measured: MeasuredParagraph,
  lineReferences?: ReadonlyMap<string, AnchorLineReference>,
): ParagraphLayout {
  const linePlan = projectAcquiredParagraphLines(paragraph, options, measured);
  let { lines } = linePlan;
  const { paragraphXPt, availableWidthPt, occurrences, numberingPlan } = linePlan;
  const resources: InlineResourceLayout[] = [];
  const drawings: DrawingLayout[] = [];
  const textBoxes: TextBoxLayout[] = [];
  const anchorResults: AnchorFrameResult[] = [];
  const anchorExclusions: WrapExclusion[] = [];
  const anchorCollisions: DrawingMLCollisionEntryPt[] = [];
  const cellContainmentRects: LayoutRect[] = [];
  const events = paragraph.runs
    .map((run, runIndex) => run.type === 'break'
      ? { kind: 'break' as const, breakKind: run.breakType, offset: occurrences.runStarts[runIndex] ?? 0 }
      : undefined)
    .filter((event): event is NonNullable<typeof event> => event !== undefined);
  const payloadsByOccurrence = new Map<
    string,
    Array<Readonly<{ run: AnchoredPayloadRun; runIndex: number }>>
  >();
  paragraph.runs.forEach((run, runIndex) => {
    if (!anchoredPayloadRun(run)) return;
    const payloads = payloadsByOccurrence.get(run.anchorAcquisitionInput!.occurrenceId) ?? [];
    payloads.push({ run, runIndex });
    payloadsByOccurrence.set(run.anchorAcquisitionInput!.occurrenceId, payloads);
  });
  const paragraphOccurrenceIds: ReadonlySet<string> = new Set(payloadsByOccurrence.keys());
  for (const [occurrenceId, payloads] of payloadsByOccurrence) {
    const acquired = acquireAnchorOccurrence(
      occurrenceId,
      payloads,
      lines,
      paragraph,
      options,
      measured.contentEndYPt - options.placement.startYPt,
      options.exclusions,
      anchorExclusions,
      options.anchorCollisions ?? [],
      anchorCollisions,
      paragraphOccurrenceIds,
      options.placement.startYPt
        + (options.placement.suppressSpaceBefore ? 0 : measured.requestedSpaceBeforePt),
      lineReferences?.get(occurrenceId),
    );
    if (!acquired) continue;
    anchorResults.push(acquired.result);
    if (acquired.cellContainmentBounds) {
      cellContainmentRects.push(acquired.cellContainmentBounds);
    }
    if (!acquired.drawing) continue;
    drawings.push(acquired.drawing);
    textBoxes.push(...acquired.textBoxes);
    if (acquired.exclusion && !options.deferredAnchorOccurrenceIds?.has(occurrenceId)) {
      anchorExclusions.push(acquired.exclusion);
    }
    if (acquired.collision) anchorCollisions.push(acquired.collision);
    const hostLine = lines[acquired.hostLineIndex];
    if (hostLine) {
      lines = lines.map((line, lineIndex) => lineIndex === acquired.hostLineIndex ? {
        ...line,
        placements: [...line.placements, {
          kind: 'drawing', range: acquired.hostRange,
          drawingId: acquired.drawing!.id,
          bounds: acquired.drawing!.inkBounds,
          advancePt: 0,
        }],
      } : line);
    }
  }
  const firstLineMovedMarkerEdgePx = options.continuesFromPrevious
    ? undefined : measured.lines[0]?.layout.numberingFirstLine?.leadingEdgePx
      ?? measured.markNumberingLeadingEdgePt;
  const firstLineCompressionPt = measured.lines[0]?.layout.lineStartCompressionPx ?? 0;
  if (numberingPlan && lines[0]) {
    const markup = numberTrackChangeMarkup(paragraph.numberingMarkerShapeInput, options.environment);
    const markerPlacements = numberingMarkerPlacements(
      numberingPlan, paragraph, options.context, paragraphXPt, availableWidthPt, lines[0],
      firstLineCompressionPt, firstLineMovedMarkerEdgePx, markup,
      lines[0].baselinePt - numberingMarkerPositionPt(paragraph, options.environment),
    );
    if (markerPlacements.length > 0) {
      lines = [markup
        ? lineWithInsertedNumber(lines[0], markerPlacements, markup, numberingPlan, paragraph, options,
            options.context.baseRtl, underlinesOverSide(options.environment))
        : { ...lines[0], placements: [...markerPlacements, ...lines[0].placements] }, ...lines.slice(1)];
    }
  }
  // Inline drawings are line content: a line's drawing placements name the
  // runs whose drawings it owns (DrawingPlacement.sourceRunIndex), recorded
  // when the line was laid out. A fragment acquires exactly the drawings of
  // the lines it keeps. A continuation is measured to the paragraph end but
  // keeps only the lines that start above its page bottom (the next page
  // acquires the rest again), so it stops at its first line below it; the
  // fragment that starts the paragraph keeps every line it measured. The
  // owned placements, ordered by run, are consumed in step with the run walk
  // below, so drawings keep source order without any search.
  const ownedInlineDrawings: InlineDrawingPlacement[] = [];
  for (const line of lines) {
    if (options.continuesFromPrevious && line.bounds.yPt >= options.placement.maximumYPt) break;
    inlineDrawingOwnershipProbe?.('line');
    for (const placement of line.placements) {
      inlineDrawingOwnershipProbe?.('placement');
      if (placement.kind === 'drawing' && placement.sourceRunIndex !== undefined) {
        ownedInlineDrawings.push(placement as InlineDrawingPlacement);
      }
    }
  }
  ownedInlineDrawings.sort((left, right) => left.sourceRunIndex - right.sourceRunIndex);
  let nextOwnedInlineDrawing = 0;
  paragraph.runs.forEach((run, runIndex) => {
    const source = runSource(options.source, runIndex);
    let ownedPlacement: InlineDrawingPlacement | undefined;
    while (ownedInlineDrawings[nextOwnedInlineDrawing]?.sourceRunIndex !== undefined
      && ownedInlineDrawings[nextOwnedInlineDrawing]!.sourceRunIndex <= runIndex) {
      const owned = ownedInlineDrawings[nextOwnedInlineDrawing++]!;
      inlineDrawingOwnershipProbe?.('owned');
      if (owned.sourceRunIndex === runIndex) ownedPlacement ??= owned;
    }
    if (run.type === 'unavailableDrawing' && run.anchorAcquisitionInput === undefined) {
      const drawingId = unavailableDrawingId(options.source, runIndex);
      const placement = ownedPlacement;
      if (placement) {
        // A line-clipped placeholder shows only the part of its box inside
        // the line, as the clipped picture does.
        const clip = placement.lineClip;
        const top = clip ? Math.max(0, clip.topPt) : 0;
        const bottom = clip ? Math.min(placement.bounds.heightPt, clip.bottomPt) : placement.bounds.heightPt;
        const inkBounds = clip ? {
          ...placement.bounds,
          yPt: placement.bounds.yPt + top,
          heightPt: Math.max(0, bottom - top),
        } : placement.bounds;
        drawings.push({
          kind: 'drawing',
          id: drawingId,
          source,
          flowDomainId: options.flowDomainId,
          flowBounds: placement.bounds,
          inkBounds,
          advancePt: 0,
          ordinaryFlow: false,
          commands: Object.freeze([{ kind: 'noop' }]),
          diagnostics: Object.freeze([
            unavailableDrawingDiagnostic(run.resourceKind, source),
          ]),
        });
      }
    }
    if (run.type === 'image') resources.push({
      kind: 'image', resourceKey: imageResourceKey(source, run.imagePath),
      intrinsicSize: { widthPt: run.widthPt, heightPt: run.heightPt },
    });
    if (run.type === 'chart') resources.push({
      kind: 'chart', resourceKey: chartResourceKey(source),
      intrinsicSize: { widthPt: run.widthPt, heightPt: run.heightPt },
    });
    if (run.type === 'math') resources.push({
      kind: 'math', resourceKey: (run as { resourceKey?: string }).resourceKey ?? stableFingerprint('math-resource', source),
      intrinsicSize: {
        widthPt: lines.flatMap((line) => line.placements).find((placement) =>
          placement.kind === 'resource' && placement.resourceKind === 'math')?.bounds?.widthPt ?? 0,
        heightPt: run.fontSize,
      },
    });
    if ((run.type === 'image' || run.type === 'chart') && !options.continuesFromPrevious) {
      const drawing = publicAnchoredResourceDrawing(run, options, runIndex);
      if (drawing) {
        drawings.push(drawing);
        const firstLine = lines[0];
        if (firstLine) lines = [{
          ...firstLine,
          placements: [...firstLine.placements, {
            kind: 'drawing',
            range: {
              start: occurrences.runStarts[runIndex] ?? 0,
              end: (occurrences.runStarts[runIndex] ?? 0) + (occurrences.runLengths[runIndex] ?? 1),
            },
            drawingId: drawing.id, bounds: drawing.inkBounds, advancePt: 0,
          }],
        }, ...lines.slice(1)];
      }
    }
    // An inline shape belongs to the fragment whose kept line owns it; a
    // shape that is not inline stays with the fragment that starts the
    // paragraph. A deleted shape is on no line of the final view.
    if (run.type === 'shape' && run.inline === true && !run.anchorAcquisitionInput
      && !options.continuesFromPrevious && !ownedPlacement
      && !revisionIsOmitted(run.revision?.kind, options.environment.showTrackedChanges)) {
      throw new Error(`Inline shape ${options.id}:drawing:${runIndex} has no retained line placement`);
    }
    if (run.type === 'shape' && !run.anchorAcquisitionInput
      && (run.inline === true ? ownedPlacement !== undefined : !options.continuesFromPrevious)) {
      // Resolve the point-space box once. Shape panel paint, retained textbox
      // flow, and the line's drawing placement must own identical geometry.
      const inlinePlacement = run.inline === true ? ownedPlacement : undefined;
      const authoredShapeRect = inlinePlacement?.bounds ?? resolvedShapeLayoutRect(run, options);
      const textBoxId = `${options.id}:textbox:${runIndex}`;
      // The box rides this paragraph's flow, so its story's page frames
      // (story-page-frames.ts) are the anchor frames' page through the
      // translation that flow still receives, when known.
      const hostFlow = options.hostFlowPageTranslationPt;
      const hostBase = options.hostPageFrames !== undefined
        ? options.hostPageFrames
        : options.anchorFrames?.page && options.anchorFrames.margin
          ? { page: options.anchorFrames.page, margin: options.anchorFrames.margin }
          : null;
      const pageFrames = hostFlow && hostBase
        ? storyPageFramesThrough(hostBase, translationAffine(hostFlow.xPt, hostFlow.yPt))
        : null;
      const textBox = acquireShapeTextBoxLayout(run, authoredShapeRect, {
        id: textBoxId,
        source,
        flowDomainId: options.flowDomainId,
        context: options.context,
        measurer: options.measurer,
        environment: options.environment,
        input: run.textBoxInput,
        acquireCompleteStory: options.acquireCompleteStory,
        ...(pageFrames ? { pageFrames } : {}),
        ...(options.anchorFrames?.column ? { parentContainer: options.anchorFrames.column } : {}),
      });
      // The wp:inline extent is the line-flow contract. A WPS text body may
      // acquire richer internal geometry, but it must not move or resize the
      // outer inline object after the line breaker has committed its advance.
      const shapeRect = run.inline === true ? authoredShapeRect : textBox?.flowBounds ?? authoredShapeRect;
      let drawing = drawingForShape(run, shapeRect, options, runIndex, run.inline === true);
      if (textBox) {
        textBoxes.push(textBox);
        drawing = { ...drawing, textBoxIds: [textBoxId] };
      }
      drawings.push(drawing);
      const firstLine = run.inline === true ? undefined : lines[0];
      if (firstLine) {
        lines = [{
          ...firstLine,
          placements: [...firstLine.placements, {
          kind: 'drawing',
          range: {
            start: occurrences.runStarts[runIndex] ?? 0,
            end: (occurrences.runStarts[runIndex] ?? 0) + (occurrences.runLengths[runIndex] ?? 1),
          },
          drawingId: drawing.id,
          bounds: drawing.inkBounds, advancePt: 0,
          }],
        }, ...lines.slice(1)];
      }
    }
  });
  if (paragraph.numbering?.picBulletImagePath && !options.continuesFromPrevious) resources.push({
    kind: 'picture-bullet',
    resourceKey: imageResourceKey(options.source, paragraph.numbering.picBulletImagePath),
    intrinsicSize: {
      widthPt: paragraph.numbering.picBulletWidthPt
        ?? paragraph.numberingMarkerShapeInput?.fontSizePt ?? 0,
      heightPt: paragraph.numbering.picBulletHeightPt
        ?? paragraph.numberingMarkerShapeInput?.fontSizePt ?? 0,
    },
  });
  if (paragraph.numbering?.picBulletImagePath && lines[0] && !options.continuesFromPrevious) {
    if (!numberingPlan) {
      throw new Error('Picture-bullet acquisition requires resolved marker font geometry');
    }
    const widthPt = paragraph.numbering.picBulletWidthPt ?? numberingPlan.markerWidthPt;
    const heightPt = paragraph.numbering.picBulletHeightPt
      ?? paragraph.numberingMarkerShapeInput?.fontSizePt;
    if (heightPt === undefined) {
      throw new Error('Picture-bullet acquisition requires resolved marker height');
    }
    const markerLeftPt = numberingMarkerPhysicalLeft({
      baseRtl: options.context.baseRtl,
      alignedLeadingEdgePt: numberingAlignedLeadingEdgePt(
        numberingPlan,
        options.context,
        paragraphXPt,
        availableWidthPt,
        lines[0],
        firstLineCompressionPt,
        firstLineMovedMarkerEdgePx === undefined ? undefined
          : { leadingEdgePx: firstLineMovedMarkerEdgePx, authoredFirstIndentPt: paragraph.indentFirst },
      ),
      authoredFirstIndentPt: paragraph.indentFirst,
      markerShiftPt: numberingPlan.markerShiftPt,
      markerWidthPt: widthPt,
    });
    lines = [{
      ...lines[0],
      placements: [{
      kind: 'resource', resourceKind: 'picture-bullet',
      ...(paragraph.numberingMarkerShapeInput?.hidden === true ? { hidden: true as const } : {}),
      range: { start: -1, end: 0 },
      resourceKey: imageResourceKey(options.source, paragraph.numbering.picBulletImagePath),
      bounds: {
        xPt: markerLeftPt,
        yPt: lines[0].baselinePt - numberingMarkerPositionPt(paragraph, options.environment) - heightPt,
        widthPt, heightPt,
      },
      advancePt: 0,
      }, ...lines[0].placements],
    }, ...lines.slice(1)];
  }
  lines = retainEffectiveTextBackground(
    lines,
    paragraph.shading,
    options.containerShading,
  );
  const contentHeightPt = measured.contentEndYPt - measured.contentStartYPt;
  const paragraphBorderEdges: ParagraphBorderEdges = options.paragraphBorderEdges ?? { top: 'top', bottom: 'bottom' };
  const topEdge = paragraphBorderEdges.top === 'none' ? null : paragraph.borders?.[paragraphBorderEdges.top];
  const bottomEdge = paragraphBorderEdges.bottom === 'none' ? null : paragraph.borders?.bottom;
  // WORD_PARAGRAPH_BOX_GAP: a box the neighbour continues also covers its
  // part of the gap between the two.
  const topSpacePt = (visibleParagraphBorder(topEdge) ? topEdge.space ?? 0 : 0)
    + (paragraphBorderEdges.gapBeforePt ?? 0);
  const bottomSpacePt = (visibleParagraphBorder(bottomEdge) ? bottomEdge.space ?? 0 : 0)
    + (paragraphBorderEdges.gapAfterPt ?? 0);
  const topOutsetPt = !options.frameGroupMember && visibleParagraphBorder(topEdge)
    ? paragraphBorderStrokeOutsetPt(topEdge) : 0;
  const bottomOutsetPt = !options.frameGroupMember && visibleParagraphBorder(bottomEdge)
    ? paragraphBorderStrokeOutsetPt(bottomEdge) : 0;
  const wordBoxSides = options.environment.layoutServices?.text.libreOfficeLineBoxes !== true;
  const leftSideVisible = visibleParagraphBorder(paragraph.borders?.left ?? null);
  const rightSideVisible = visibleParagraphBorder(paragraph.borders?.right ?? null);
  const sideReachPt = !wordBoxSides || options.frameGroupMember && !leftSideVisible && !rightSideVisible
    && !(paragraph.framePr?.hSpace) ? 0 : WORD_PARAGRAPH_BOX_SIDE_REACH_PT;
  if (paragraph.shading && sideReachPt > 0) lines = withWrapFillReach(lines, sideReachPt);
  const borderBounds = paragraphDecorationBox(
    paragraph,
    lines,
    paragraphXPt,
    availableWidthPt,
    measured.contentStartYPt,
    contentHeightPt,
    topSpacePt,
    bottomSpacePt,
    sideReachPt,
  );
  // `word-paragraph-box-side-reach`: a side stroke grows outward from the box
  // edge, and the top and bottom rules reach its outer edge. A LibreOffice
  // producer centres a single stroke on the edge instead.
  const sideOutsetPt = (edge: NonNullable<ParagraphAcquisitionInput['borders']>['left']): number => {
    if (!visibleParagraphBorder(edge)) return 0;
    const outsetPt = options.frameGroupMember ? edge.width : paragraphBorderStrokeOutsetPt(edge);
    if (wordBoxSides) return outsetPt;
    const { style } = retainedBorderTreatment(edge.style, edge.width);
    return (style === 'double' || style === 'compound') && outsetPt > edge.width ? outsetPt : 0;
  };
  const leftOutsetPt = sideOutsetPt(paragraph.borders?.left ?? null);
  const rightOutsetPt = sideOutsetPt(paragraph.borders?.right ?? null);
  // `word-paragraph-box-side-reach`: with a left border alone the fill leaves
  // out the left w:space.
  const unfilledLeftPt = wordBoxSides && leftSideVisible && !rightSideVisible ? paragraph.borders!.left!.space ?? 0 : 0;
  const borderEntries: Array<readonly [
    NonNullable<import('./types.js').BorderSegment['edge']>,
    NonNullable<ParagraphAcquisitionInput['borders']>['top'],
  ]> = paragraph.borders ? [
    ...(paragraphBorderEdges.top === 'none'
      ? [] : [[paragraphBorderEdges.top, paragraph.borders[paragraphBorderEdges.top]] as const]),
    ['right', paragraph.borders.right],
    ...(paragraphBorderEdges.bottom === 'none'
      ? [] : [['bottom', paragraph.borders.bottom] as const]),
    ['left', paragraph.borders.left],
  ] : [];
  const borderSegments = paragraph.borders
    ? borderEntries.flatMap(([side, edge]) => {
        if (!visibleParagraphBorder(edge)) return [];
        const horizontal = side === 'top' || side === 'between' || side === 'bottom';
        const atEnd = side === 'right' || side === 'bottom';
        // The outer strokes sit outside the shading box and reach each
        // other's outer edge so even the farthest rail joins.
        const wave = options.frameGroupMember ? undefined : wordParagraphWaveBorder(edge.style, edge.width ?? 0);
        const treatment = retainedBorderTreatment(edge.style, edge.width);
        // WORD_PARAGRAPH_BORDER_FLOW_RESERVATION: a double/compound pattern
        // has its whole thickness (3w for double, summed rails and gaps for
        // compound) on every side. Flow reserves it above and below the
        // text.
        const bandPt = !options.frameGroupMember
          && (treatment.style === 'double' || treatment.style === 'compound')
          ? paragraphBorderStrokeOutsetPt(edge) : undefined;
        const outer = side === 'top' || side === 'bottom';
        const coordinate = horizontal
          ? atEnd
            ? borderBounds.yPt + borderBounds.heightPt + bottomOutsetPt / 2
            : borderBounds.yPt - topOutsetPt / 2
          : atEnd
            ? borderBounds.xPt + borderBounds.widthPt + rightOutsetPt / 2
            : borderBounds.xPt - leftOutsetPt / 2;
        return [{
          edge: side,
          from: horizontal
            ? { xPt: borderBounds.xPt - (outer ? leftOutsetPt : 0), yPt: coordinate }
            : { xPt: coordinate, yPt: borderBounds.yPt - topOutsetPt },
          to: horizontal
            ? { xPt: borderBounds.xPt + borderBounds.widthPt + (outer ? rightOutsetPt : 0), yPt: coordinate }
            : { xPt: coordinate, yPt: borderBounds.yPt + borderBounds.heightPt + bottomOutsetPt },
          color: edge.color ? `#${edge.color}` : '#000000',
          widthPt: edge.width,
          ...treatment,
          ...(bandPt !== undefined && bandPt > edge.width ? { paragraphBandPt: bandPt } : {}),
          ...(wave ? { wave } : {}),
        }];
      })
    : [];
  // WORD_HIDDEN_ANCHOR_PARAGRAPH_JOINS_NEXT: a joining paragraph has no spacing.
  const trailingExtentPt = paragraph.joinsNextParagraph
    ? 0 : options.trailingExtentPt ?? measured.requestedSpaceAfterPt;
  const cellContainmentBounds = unionLayoutRects(cellContainmentRects);
  // The result is sealed in place as processed plain data only when the
  // whole acquisition is engine-built (acquisitionYieldsOwnedPlainData).
  // Everything the retained graph can alias comes from these inputs:
  //   - options.environment.layoutServices (text/images/math): font routes,
  //     shaped spans, ink bounds and image/math records are aliased into the
  //     lines; they must be engine-owned service components.
  //   - every other object field of `options` (context, including the
  //     service-derived context.numberingMarkerGeometry; exclusions;
  //     anchorCollisions; source; placement; anchor frames and maps; ...),
  //     `paragraph` (runs, bookmarks, shading) and `measured`: these are
  //     engine-built only when the engine's own layout run issued the
  //     environment (environment.engineIssued), because that run takes them
  //     from the sealed source store and its own computation over the same
  //     services.
  //   - primitives (id, flowDomainId, ordinaryFlow, trailingExtentPt, ...)
  //     carry no aliasable data.
  // A caller-built acquisition fails the check and takes the unsealed path
  // below, which is main's code: it aliases its inputs with main's timing
  // and leaves the graph freeze-only, so a later plain-data snapshot copies
  // it again, reading through accessors and proxies. The sealed path copies
  // the caller-visible containers first so the processed graph aliases none
  // of them. A new acquisition input must be classified here and in
  // service-plain-data-boundary.test.ts.
  const ownedPlainData = acquisitionYieldsOwnedPlainData(options.environment);
  const retainedSource: SourceRef = ownedPlainData ? {
    story: options.source.story,
    storyInstance: options.source.storyInstance,
    path: [...options.source.path],
  } : options.source;
  const externalExclusions = ownedPlainData && options.exclusions.length > 0
    ? snapshotPlainData(options.exclusions, 'ParagraphLayout.exclusions')
    : options.exclusions;
  const externalAnchorCollisions = ownedPlainData && options.anchorCollisions?.length
    ? snapshotPlainData(options.anchorCollisions, 'ParagraphLayout.anchorCollisions')
    : (options.anchorCollisions ?? []);
  const retainedInput: AcquiredParagraphLayoutInput = {
    kind: 'paragraph', id: options.id, source: retainedSource,
    ...(paragraph.paragraphId !== undefined ? { paragraphId: paragraph.paragraphId } : {}),
    // `word-section-tblrv-line-strip`: lines of a vertical-lr page frame are
    // reflected across their own block band at projection.
    ...(linesBlockReflected(options.environment) ? { lineFrame: 'block-reflected' as const } : {}),
    flowDomainId: options.flowDomainId, ordinaryFlow: options.ordinaryFlow,
    ...(paragraph.styleId !== undefined ? { styleId: paragraph.styleId } : {}),
    ...(!options.continuesFromPrevious && paragraph.bookmarks?.length
      ? { bookmarkStarts: ownedPlainData ? [...paragraph.bookmarks] : paragraph.bookmarks }
      : {}),
    flowBounds: {
      xPt: options.placement.paragraphXPt, yPt: options.placement.startYPt,
      widthPt: options.placement.availableWidthPt,
      heightPt: measured.contentEndYPt - options.placement.startYPt + trailingExtentPt,
    },
    inkBounds: {
      ...(paragraph.shading || paragraph.borders
        ? { ...borderBounds, xPt: borderBounds.xPt + unfilledLeftPt, widthPt: borderBounds.widthPt - unfilledLeftPt }
        : {
            xPt: paragraphXPt,
            yPt: measured.contentStartYPt,
            widthPt: Math.max(0, ...lines.map((line) => line.bounds.widthPt)),
            heightPt: contentHeightPt,
          }),
    },
    spacing: {
      beforePt: options.placement.suppressSpaceBefore ? 0 : measured.requestedSpaceBeforePt,
      afterPt: trailingExtentPt,
    },
    contextualSpacing: paragraph.contextualSpacing ?? false,
    ...(compatOf(options.environment).additiveParagraphGap ? { additiveParagraphGap: true as const } : {}),
    lines, borders: borderSegments,
    shading: paragraph.shading ? { color: `#${paragraph.shading}` } : undefined,
    resources, drawings, textBoxes, events,
    exclusions: mergeParagraphExclusions(externalExclusions, anchorExclusions),
    ...(cellContainmentBounds ? { cellContainmentBounds } : {}),
    anchorCollisions: mergeAnchorCollisions(
      externalAnchorCollisions,
      anchorCollisions,
    ),
    ...(anchorResults.length ? { anchorFrames: anchorResults } : {}),
    paragraphMark: measured.markOnly ? {
      ...(measured.markWrapBounds ? { wrapBounds: paragraph.shading && sideReachPt > 0
        ? { ...measured.markWrapBounds, xPt: measured.markWrapBounds.xPt - sideReachPt,
            widthPt: measured.markWrapBounds.widthPt + 2 * sideReachPt }
        : measured.markWrapBounds } : {}),
      ...((measured.markPageEdgeOverhangPt ?? 0) > 0
        ? { pageEdgeOverhangPt: measured.markPageEdgeOverhangPt } : {}),
      hidden: paragraph.markVanish === true,
      bounds: { xPt: paragraphXPt, yPt: measured.contentStartYPt, widthPt: 0, heightPt: contentHeightPt },
    } : undefined,
  };
  return ownedPlainData
    ? finalizeParagraphLayout(retainedInput, undefined, undefined, true)
    : layoutParagraph(retainedInput);
}

const translatePointY = (point: PointPt, yPt: number): PointPt =>
  translatePoint(point, { xPt: 0, yPt });
const translateRectY = (rect: LayoutRect, yPt: number): LayoutRect =>
  translateRect(rect, { xPt: 0, yPt });
const translateDrawingY = (drawing: DrawingLayout, yPt: number): DrawingLayout =>
  translateDrawing(drawing, { xPt: 0, yPt });
const translatePlacementY = (
  placement: import('./types.js').ParagraphPlacement,
  yPt: number,
): import('./types.js').ParagraphPlacement => translatePlacement(placement, { xPt: 0, yPt });
const translateLineY = (line: LineLayout, yPt: number): LineLayout =>
  translateLine(line, { xPt: 0, yPt });
const translateParagraphY = (paragraph: ParagraphLayout, yPt: number): ParagraphLayout =>
  translateParagraphLayout(paragraph, { xPt: 0, yPt });
const translateTextBoxY = (textBox: TextBoxLayout, yPt: number): TextBoxLayout =>
  translateTextBox(textBox, { xPt: 0, yPt });

function sliceParagraphDecoration(
  acquired: ParagraphLayout,
  selected: readonly LineLayout[],
  deltaYPt: number,
  continuation: NonNullable<ParagraphLayout['continuation']>,
): Readonly<{ box: LayoutRect; borders: ParagraphLayout['borders'] }> | null {
  if (!acquired.shading && acquired.borders.length === 0) return null;
  const first = selected[0];
  const last = selected.at(-1);
  if (!first || !last) return {
    box: translateRectY(acquired.inkBounds, deltaYPt),
    borders: [],
  };
  const decorationTopPt = acquired.inkBounds.yPt;
  const decorationBottomPt = decorationTopPt + acquired.inkBounds.heightPt;
  const ownedTopPt = continuation.continuesFromPrevious
    ? Math.max(decorationTopPt, first.bounds.yPt)
    : decorationTopPt;
  const ownedBottomPt = continuation.continuesOnNext
    ? Math.min(decorationBottomPt, last.bounds.yPt + last.advancePt)
    : decorationBottomPt;
  const box: LayoutRect = {
    xPt: acquired.inkBounds.xPt,
    yPt: ownedTopPt + deltaYPt,
    widthPt: acquired.inkBounds.widthPt,
    heightPt: Math.max(0, ownedBottomPt - ownedTopPt),
  };
  const borders = acquired.borders.flatMap((border) => {
    if ((border.edge === 'top' || border.edge === 'between')
      && continuation.continuesFromPrevious) return [];
    if (border.edge === 'bottom' && continuation.continuesOnNext) return [];
    // Keep acquired rule positions and corner joins at owned ends. Only a
    // continuation cut truncates its side segments.
    const side = border.edge === 'left' || border.edge === 'right';
    return [{
      ...border,
      from: side && continuation.continuesFromPrevious
        ? { xPt: border.from.xPt, yPt: box.yPt }
        : translatePointY(border.from, deltaYPt),
      to: side && continuation.continuesOnNext
        ? { xPt: border.to.xPt, yPt: box.yPt + box.heightPt }
        : translatePointY(border.to, deltaYPt),
    }];
  });
  return { box, borders };
}

const CELL_BOX_VERTICAL_FRAMES: ReadonlySet<string> = new Set(['page', 'margin', 'topMargin', 'bottomMargin']);

/** A cell paragraph in a fragment of a row split across pages: each overlay
 * aligned in the cell box (`word-layout-in-cell-reference-box`) returns to
 * the place it has without the box and travels with the paragraph again. The
 * same paragraph when it holds none. */
export function paragraphInSplitRow(paragraph: ParagraphLayout): ParagraphLayout {
  if (!paragraph.drawings.some((drawing) => drawing.anchorLayer?.splitRowTranslationPt)) return paragraph;
  const moved = new Map<string, PointPt>();
  const drawings = paragraph.drawings.map((drawing) => {
    const delta = drawing.anchorLayer?.splitRowTranslationPt;
    if (!delta) return drawing;
    for (const id of [drawing.id.replace(':drawing:', ':textbox:'), ...(drawing.textBoxIds ?? [])]) moved.set(id, delta);
    const { cellTopVertical: _cellTopVertical, splitRowTranslationPt: _translation, ...anchorLayer } = drawing.anchorLayer!;
    return Object.freeze({ ...translateDrawing(drawing, delta), anchorLayer: Object.freeze(anchorLayer) });
  });
  return Object.freeze({
    ...paragraph,
    drawings: Object.freeze(drawings),
    textBoxes: Object.freeze(paragraph.textBoxes.map((textBox) => {
      const delta = moved.get(textBox.id);
      return delta ? translateTextBox(textBox, delta) : textBox;
    })),
  });
}

/** Produces a continuation without reacquiring text or touching a measurer. */
const engineContinuations = new WeakSet<object>();

/** A continuation the engine builds for sliceParagraphLayout: a fresh literal
 * of primitives, frozen and recorded so a slice of an engine-built paragraph
 * at it may be sealed in place. */
export function engineContinuation(
  continuation: NonNullable<ParagraphLayout['continuation']>,
): NonNullable<ParagraphLayout['continuation']> {
  engineContinuations.add(Object.freeze(continuation));
  return continuation;
}

export function sliceParagraphLayout(
  acquired: ParagraphLayout,
  continuation: NonNullable<ParagraphLayout['continuation']>,
  id = `${acquired.id}:${continuation.lineStart}-${continuation.lineEnd}`,
): ParagraphLayout {
  const selected = acquired.lines.slice(continuation.lineStart, continuation.lineEnd);
  const first = selected[0];
  const last = selected.at(-1);
  // A continuation cut from lines measured earlier in the same flow (a table
  // cell slice starting at lineStart > 0) is placed in a new flow slice.
  // Preserve the acquired x/range geometry, but make its first retained line
  // own the same local y origin as the original paragraph so placement
  // translates one coherent coordinate space instead of carrying the
  // preceding page's consumed line offset. A body continuation is remeasured
  // at its new location (lineStart 0); its first line already sits where that
  // location's wrap places it (§20.4.2.20 topAndBottom skips the band), and
  // rebasing it would paint it inside a page-owned float's exclusion.
  const deltaYPt = continuation.continuesFromPrevious && continuation.lineStart > 0 && first
    ? acquired.flowBounds.yPt - first.bounds.yPt
    : 0;
  const rebasedSelected = deltaYPt === 0
    ? selected
    : selected.map((line) => translateLineY(line, deltaYPt));
  const rebasedFirst = rebasedSelected[0];
  const rebasedLast = rebasedSelected.at(-1);
  const lineInkBounds = rebasedFirst && rebasedLast ? {
    xPt: Math.min(...rebasedSelected.map((line) => line.bounds.xPt)),
    yPt: rebasedFirst.bounds.yPt,
    widthPt: Math.max(...rebasedSelected.map((line) => line.bounds.xPt + line.bounds.widthPt))
      - Math.min(...rebasedSelected.map((line) => line.bounds.xPt)),
    heightPt: rebasedLast.bounds.yPt + rebasedLast.bounds.heightPt - rebasedFirst.bounds.yPt,
  } : acquired.inkBounds;
  const decoration = sliceParagraphDecoration(
    acquired,
    selected,
    deltaYPt,
    continuation,
  );
  const drawingIds = new Set(selected.flatMap((line) => line.placements.flatMap((placement) =>
    placement.kind === 'drawing' ? [placement.drawingId] : [])));
  const drawings = acquired.drawings
    .filter((drawing) => drawingIds.has(drawing.id))
    .map((drawing) => drawing.anchorLayer?.verticalOwnership === 'page'
      ? drawing : translateDrawingY(drawing, deltaYPt));
  const cellContainmentBounds = unionLayoutRects(
    drawings
      .filter((drawing) => drawing.anchorLayer?.cellContainment === true)
      .map((drawing) => drawing.flowBounds),
  );
  const acquiredHostAnchorOccurrenceIds = new Set(acquired.drawings.flatMap((drawing) => {
    if (drawing.anchorLayer?.verticalOwnership !== 'host') return [];
    const occurrenceId = drawing.anchorLayer.acquisitionOccurrenceId
      ?? drawing.anchorLayer.occurrenceId;
    return occurrenceId === undefined ? [] : [occurrenceId];
  }));
  const retainedHostAnchorOccurrenceIds = new Set(drawings.flatMap((drawing) => {
    if (drawing.anchorLayer?.verticalOwnership !== 'host') return [];
    const occurrenceId = drawing.anchorLayer.acquisitionOccurrenceId
      ?? drawing.anchorLayer.occurrenceId;
    return occurrenceId === undefined ? [] : [occurrenceId];
  }));
  const resourceKeys = new Set(selected.flatMap((line) => line.placements.flatMap((placement) =>
    placement.kind === 'resource' ? [placement.resourceKey] : [])));
  for (const drawing of drawings) {
    for (const command of drawing.commands) {
      if (command.kind === 'resource') resourceKeys.add(command.resourceKey);
    }
  }
  const textBoxIds = new Set(drawings.flatMap((drawing) => [
    drawing.id.replace(':drawing:', ':textbox:'),
    ...(drawing.textBoxIds ?? []),
  ]));
  const stationaryTextBoxIds = new Set(drawings
    .filter((drawing) => drawing.anchorLayer?.verticalOwnership === 'page'
      || drawing.orientation === 'upright-physical')
    .flatMap((drawing) => drawing.textBoxIds ?? []));
  const drawingSourceKeys = new Set(drawings.map((drawing) =>
    stableFingerprint('source-occurrence', drawing.source)));
  const lineRangeStart = first?.range.start;
  const lineRangeEnd = last?.range.end;
  const {
    bookmarkStarts: acquiredBookmarkStarts,
    ...acquiredWithoutBookmarkStarts
  } = acquired;
  return finalizeParagraphLayout({
    ...acquiredWithoutBookmarkStarts,
    kind: 'paragraph', id,
    ...(!continuation.continuesFromPrevious && acquiredBookmarkStarts?.length
      ? { bookmarkStarts: acquiredBookmarkStarts }
      : {}),
    lines: acquired.lines,
    flowBounds: {
      ...acquired.flowBounds,
      yPt: acquired.flowBounds.yPt,
    },
    ...(acquired.clipBounds
      ? { clipBounds: translateRectY(acquired.clipBounds, deltaYPt) }
      : {}),
    spacing: {
      beforePt: continuation.continuesFromPrevious ? 0 : acquired.spacing.beforePt,
      afterPt: continuation.continuesOnNext ? 0 : acquired.spacing.afterPt,
      ...(acquired.spacing.borderBeforePt && !continuation.continuesFromPrevious
        ? { borderBeforePt: acquired.spacing.borderBeforePt } : {}),
      ...(acquired.spacing.borderAfterPt && !continuation.continuesOnNext
        ? { borderAfterPt: acquired.spacing.borderAfterPt } : {}),
    },
    inkBounds: decoration?.box ?? lineInkBounds,
    borders: decoration?.borders ?? acquired.borders
      .map((border) => ({
        ...border,
        from: translatePointY(border.from, deltaYPt),
        to: translatePointY(border.to, deltaYPt),
      })),
    resources: acquired.resources.filter((resource) => resourceKeys.has(resource.resourceKey)),
    drawings,
    cellContainmentBounds: cellContainmentBounds ?? undefined,
    textBoxes: acquired.textBoxes
      .filter((textBox) =>
        textBoxIds.has(textBox.id)
        || drawingSourceKeys.has(stableFingerprint('source-occurrence', textBox.source)))
      .map((textBox) => stationaryTextBoxIds.has(textBox.id)
        ? textBox : translateTextBoxY(textBox, deltaYPt)),
    events: lineRangeStart === undefined || lineRangeEnd === undefined
      ? []
      : acquired.events.filter((event) => event.offset >= lineRangeStart
        && (event.offset < lineRangeEnd
          || (!continuation.continuesOnNext && event.offset === lineRangeEnd))),
    exclusions: acquired.exclusions
      .filter((exclusion) => exclusion.verticalOwnership === 'page'
        || exclusion.anchorOccurrenceId === undefined
        || !acquiredHostAnchorOccurrenceIds.has(exclusion.anchorOccurrenceId)
        || retainedHostAnchorOccurrenceIds.has(exclusion.anchorOccurrenceId))
      .map((exclusion) => ({
        ...exclusion,
        bounds: exclusion.verticalOwnership === 'page'
          ? exclusion.bounds : translateRectY(exclusion.bounds, deltaYPt),
        polygon: exclusion.verticalOwnership === 'page'
          ? exclusion.polygon
          : exclusion.polygon.map((point) => translatePointY(point, deltaYPt)),
      })),
    anchorCollisions: (acquired.anchorCollisions ?? [])
      .filter((entry) => entry.verticalOwnership === 'page'
        || !acquiredHostAnchorOccurrenceIds.has(entry.occurrenceId)
        || retainedHostAnchorOccurrenceIds.has(entry.occurrenceId))
      .map((entry) => ({
        ...entry,
        bounds: entry.verticalOwnership === 'page'
          ? entry.bounds : translateRectY(entry.bounds, deltaYPt),
      })),
    ...(continuation.continuesOnNext
      ? { paragraphMark: undefined }
      : acquired.paragraphMark
        ? { paragraphMark: {
            ...acquired.paragraphMark,
            bounds: translateRectY(acquired.paragraphMark.bounds, deltaYPt),
            ...(acquired.paragraphMark.wrapBounds ? { wrapBounds: translateRectY(acquired.paragraphMark.wrapBounds, deltaYPt) } : {}),
          } }
        : {}),
    continuation,
  }, acquired, rebasedSelected,
  // Sealed only when every object it retains is engine-built: the acquired
  // paragraph has engine provenance and the engine built the continuation
  // (engineContinuation). A caller's continuation is retained as main
  // retains it, read through whenever the slice is read.
  hasEngineProvenance(acquired) && engineContinuations.has(continuation));
}


/** Logical source presence is independent of acquired advance: authored
 * tracking may make an atomic U+0020 exactly zero-width. Match the existing
 * terminal walk through empty text and zero-advance anchor carriers. */
function hasLogicalTailSpace(segments: readonly MeasuredLinePlanSegment[]): boolean {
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
function trailingAdvancePt(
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
