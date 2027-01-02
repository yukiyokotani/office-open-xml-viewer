import { layoutLimitScaleOf } from './runtime-state.js';
import { compatOf } from './compat-profile.js';
import { shadowInkBounds } from './vml-shadow.js';
import { createParagraphAnchorReferenceWorkBudget } from './resource-budgets.js';
import { addExactRational, exactRationalFromNumber, exactRationalToNumberUp } from './exact-geometry.js';
import { revisionIsOmitted } from './revision-visibility.js';
import { getPresetTextRect } from '@silurus/ooxml-core';
import { wordExactRowDrawingKeepsBlockIntervalOnly } from './table-compatibility.js';
import {
  effectiveParagraphTabStops,
  mapKinsokuRuleFields,
  paragraphGridRightAdjustmentPt,
  type ParagraphLayoutContext,
} from '../layout-context.js';
import {
  measureParagraph,
  type MeasuredParagraph,
  type ParagraphMeasurementEnvironment,
  type ParagraphPlacement as MeasurementPlacement,
} from '../paragraph-measure.js';
import { createFloatWrapOracle, type WrapOracle } from './float-wrap-oracle.js';
import { retainedAnchorChildFrame } from './retained-anchor-child-frame.js';
import { planRetainedAnchorShape } from './retained-anchor-shape.js';
import type { LayoutLine } from '../line-layout.js';
import { EAST_ASIAN_RE, shapeRunToDocRun } from './text.js';
import { numberTrackChangeMarkup } from './track-changes.js';
import {
  WORD_PARAGRAPH_BOX_SIDE_REACH_PT,
  wordTextBoxContentClipBounds,
  wordUnwrappedTextBoxMaximumBandPt,
  libraryUnwrappedVerticalTextBoxMaximumBandPt,
} from './paint-compatibility.js';
import type { DocRun } from '../types.js';
import { jcIsFullyJustified, jcStretchesLastLine } from '../bidi-line.js';
import { imageResourceKey, vmlPictureResourceKey, vmlStrokeResourceKey, vmlEdgeResourceKey } from './source-key.js';
import { stableFingerprint } from './fingerprint.js';
import {
  normalizeTextBoxInput,
  type NormalizedTextBoxParagraphInput,
  type TextBoxAcquisitionInput,
} from './textbox-input.js';
import { numberingMarkerPhysicalLeft } from './numbering-marker.js';
import {
  deepFreezePlainData,
  acquisitionYieldsOwnedPlainData,
  snapshotPlainData,
} from './plain-data.js';
import { retainedBorderTreatment } from './border-treatment.js';
import type { ParagraphBorderEdges } from './paragraph-border-adjacency.js';
import {
  paragraphBorderStrokeOutsetPt,
  wordCompoundBorderLinesPt,
  wordParagraphWaveBorder,
} from './paragraph-border-adjacency.js';
import {
  resolveAnchorFrame,
  resolveAnchorObjectSize,
  type AnchorReferenceFramesInput,
  type AnchorFrameResult,
} from './anchor-frame.js';
import { paragraphGapFoldOf, paragraphGapPt } from './paragraph-spacing.js';
import { translateRect, translateTextBox } from './retained-geometry-translation.js';

export { translateParagraphLayout } from './retained-geometry-translation.js';
import {
  ExactConvergenceError,
  convergeExactState,
} from './convergence.js';
import { LayoutInvariantError } from './diagnostics.js';
import {
  paragraphAcquisitionCacheOf,
  type ParagraphAcquisitionRuntimeCache,
} from './runtime-state.js';
import { withReferenceResults } from './reference-fields.js';
import {
  wordCellAnchorBehavior,
  wordLayoutInCellOwnsRowContainment,
  wordRotatedCellPictureFrames,
  wordRotatedCellPictureSpace,
  wordRotatedCellWrappingPicturePlacement,
  wordLayoutInCellReferenceHeightPt,
  wordTextBoxVisibleAnchorExtentPt,
  wordGridPictureLineOriginPt,
  wordWrappingFloatMinTopPt,
  wordWrappingFloatPageRisePt,
  wordWrappingFloatsStayOnPage,
} from './anchor-compatibility.js';
import { unionLayoutRects } from './rect-union.js';
import {
  createSectionRegionCoordinateSpace,
  transformRect,
  uprightPhysicalExtent,
  uprightResourceOrientation,
} from './coordinate-space.js';
import { composeAffine, translationAffine } from './affine.js';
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
import type { ParagraphAcquisitionInput } from './text.js';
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
  ParagraphLayout,
  ParagraphPlacement,
  PointPt,
  SourceRef,
  StoryLayout,
  TextBoxLayout,
  WrapExclusion,
} from './types.js';
import {
  CELL_BOX_VERTICAL_FRAMES,
  rotatedCellPictureTurn,
  usesCarriedNoteMargin,
  verticalSectionReferenceFrames,
  wordMode14AnchorLineExemptions,
  wordMode14ColumnLineStartOrigin,
  wordMode14ColumnOriginApplies,
  wrapExclusionFloatRects,
} from './anchor-line-reference.js';
import {
  isPlacedFromPage,
  anchorAxisOwnership,
  anchorCollisionBlockers,
  anchorObstacleMove,
  logicalRectToUprightDrawingLocal,
  PAGE_FLOW_STORIES,
  projectPhysicalAnchorResult,
  rectanglePolygon,
  resizeResolvedAnchorGeometry,
  uprightDrawingLocalRectToLogical,
  uprightPhysicalDrawingTransform,
  withSideMargins,
} from './anchor-resolved-geometry.js';
import { linesBlockReflected, underlinesOverSide } from './line-decorations.js';
import {
  attachBarTabRules,
  logicalOccurrenceMap,
  planMeasuredLines,
  rebaseMeasuredLineRanges,
} from './measured-line-plan.js';
import {
  immutableMeasuredLine,
  lineBreakingDependsOnPosition,
  paragraphAcquisitionCacheKey,
  paragraphAcquisitionKey,
  placeCachedLineBreaking,
  settledStart,
} from './paragraph-acquisition-key.js';
import type {
  AnchorReflowMoves,
  ParagraphAcquisitionOptions,
  ShapeTextBoxAcquisitionOptions,
} from './paragraph-acquisition-options.js';
import {
  paragraphDecorationBox,
  retainEffectiveTextBackground,
  visibleParagraphBorder,
  withWrapFillReach,
} from './paragraph-decoration.js';
import {
  canonicalOwnedExclusions,
  exclusionSetState,
  externalExclusionOccurrenceIds,
  mergeAnchorCollisions,
  mergeParagraphExclusions,
} from './paragraph-exclusions.js';
import {
  lineWithInsertedNumber,
  numberingAlignedLeadingEdgePt,
  numberingFirstLineWindow,
  numberingMarkerHostLine,
  numberingMarkerPlacements,
  numberingMarkerPositionPt,
  retainedNumberingPlan,
  wordAutoMultipleOverhangScope,
} from './paragraph-numbering.js';
import {
  finalizeParagraphLayout,
  layoutParagraph,
  translateParagraphY,
} from './paragraph-slice.js';
import {
  anchoredPayloadRun,
  type AnchoredPayloadRun,
  chartResourceKey,
  drawingForShape,
  publicAnchoredResourceDrawing,
  resolvedShapeLayoutRect,
  runSource,
  shapePlanDiagnostics,
  unavailableDrawingDiagnostic,
  unavailableDrawingId,
} from './run-drawing.js';
import { paragraphLineWork, resumeBrokenParagraph, retainBrokenParagraph } from './paragraph-resume.js';
import {
  alignedAutofitTranslation,
  orientVerticalTextBoxParagraph,
  orientVerticalTextBoxStory,
  quarterTurnedRect,
  retainedTextBoxVerticalMode,
  textBoxAnchorOffsetPt,
  textBoxLineExtents,
  textBoxLogicalInsets,
  type TextBoxShape,
  translateTextBoxStory,
  turnsTextUpsideDown,
} from './textbox-geometry.js';
import {
  fittedUnwrappedTextBox,
  unwrappedBoxTakesTextExtent,
  unwrappedTextBoxContainerFit,
  unwrappedTextBoxFit,
  type UnwrappedTextBoxFit,
  type UnwrappedTextBoxPass,
  unwrappedTextBoxShrunk,
} from './textbox-unwrapped-fit.js';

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
  const behavior = wordCellAnchorBehavior(
    outer.run.anchorAcquisitionInput.behavior, compatOf(options.environment),
    // The parser turns layoutInCell off for a shape it places from the page
    // (WORD_STORY_VML_PAGE_POSITION).
    options.anchorCellBounds !== undefined && options.environment.verticalCellPictureTurn === undefined
      && outer.run.anchorAcquisitionInput.storyPagePosition !== true,
  );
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
        // A framed paragraph stands in its frame, not in the column of the body.
        paragraphLine: options.frameGroupMember === true
          ? { xPt: options.placement.paragraphXPt, widthPt: options.placement.availableWidthPt } : null,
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

/** Inline shape runs whose text box fitInlineUnwrappedTextBoxes fitted. */
const settledInlineTextBoxes = new WeakSet<object>();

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
        verticalCellLines: undefined,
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
  if (!lineTemplate && cache && continuation) {
    lineTemplate = resumeBrokenParagraph(cache, paragraph, options, continuation.boundary);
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
    paragraphLineWork.lines += immutableMeasured.lines.length;
    if (cacheKey !== undefined) cache!.set(paragraph, cacheKey, acquired);
    if (reusableLineKey !== undefined && !lineTemplate && !immutableMeasured.markOnly) {
      cache!.setLineBreaking(paragraph, reusableLineKey, immutableMeasured);
    }
    if (cache && !lineTemplate) retainBrokenParagraph(cache, paragraph, options, immutableMeasured);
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
        const compoundLinesPt = bandPt === undefined
          ? undefined : wordCompoundBorderLinesPt(edge.style, edge.width);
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
          ...(compoundLinesPt ? { compoundLinesPt } : {}),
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
