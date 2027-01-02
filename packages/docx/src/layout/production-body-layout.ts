import { wordParagraphFrameGeometry, wordWrappingFloatPageRisePt, wordWrappingFloatsStayOnPage } from './anchor-compatibility.js';
import { layoutLimitScaleOf } from './runtime-state.js';
import { noteOverflowAllowed, noteOverflowPolicyOf, NoteOverflowRecoveryRequired,
  attachNoteRecoveryOwner, noteRecoveryOwnerOf } from './note-overflow-policy.js';
import { bodyLayoutPageLimit } from './resource-budgets.js';
import { isInlineDrawingRun, wordNoteNumberFormat } from './line-compatibility.js';
import { registerFootnoteTable, registerFootnoteTableDestination } from './footnote-table-fragmentation.js';
import { storyHasPaginationFields } from './pagination-fields.js';
import { deepFreezePlainData, deepFreezePlainDataWithFrozenAliases } from './plain-data.js';
import { quarterTurnMathMetadataService } from './resources.js';
import { hostWrappingFloatsByLine, pageOwnedAnchorKeysByLine, type HostFloatAnchor } from './anchor-line-deferral.js';
import type { CjkLang } from '@silurus/ooxml-core';
import type {
  BodyElement,
  DocParagraph,
  DocTableCell,
  FramePr,
  ImageRun,
  ChartRun,
  ShapeRun,
  SectionProps,
} from '../types';
import type { ResolvedFontMetric } from '@silurus/ooxml-core';
import { type FloatRect, isWrapFloat } from '../float-layout.js';
import {
  type FrameBox,
  computeFrameBox,
  frameWrapExclusionMode,
  frameXContainer,
  pushFloatRect,
  registerFrameFloat,
} from '../frame-geometry.js';
import type { PageStoryDrawingExclusion, PageStoryTableExclusion } from './header-footer-reserve.js';
import { translateTableLayout } from './retained-geometry-translation.js';
import { resolveFloatingTableBoxPt } from '../float-table-geometry.js';
import { xContainer, yContainer, resolveAnchorX, resolveAnchorY } from '../anchor-geometry.js';
import { enterTableCellStoryContext, resolveParagraphLayoutContext, resolveSectionLayoutContext, tableCellFlowsHorizontally, withoutClosingMarkHangAdmission, withoutCjkClosingMarkHang, type DocumentLayoutSettings, type SectionLayoutContext, type StoryContext } from '../layout-context.js';
import type {
  BlockLayoutAlgorithms,
  BlockLayoutResult,
  DeepReadonly,
  FlowBlockPlacement,
  FlowContainer,
  DrawingMLCollisionRegistrySnapshotPt,
  LayoutServices,
  FloatRegistryEntryPt,
  LayoutRect,
  FloatRegistrySnapshotPt,
  DrawingMLCollisionEntryPt,
  SectionFlow,
  NoteLayout,
  NoteSeparatorLayout,
  ParagraphLayout,
  SourceRef,
  StoryBlockInput,
  StoryLayout,
  TableLayout,
  TableLayoutInput,
  TableColumnLayoutInput,
  TablePreferredWidthConstraint,
} from './types.js';
import {
  floatingTableRegistryDelta,
  validateFloatingTableRegistryDelta,
} from './floating-table-transaction.js';
import {
  FLOAT_OVERLAP_EPS, FLOAT_PAGE_RIGHT_SLACK, floatRectParticipant, floatRegistryParticipant,
  floatingTableAvoidance, resolveBlockFlowAdmission, resolveFloatPlacement,
} from './floats.js';
import type { LayoutOptions } from './options.js';
import { createStoryLayoutCache, type StoryLayoutCache } from './story-layout-cache.js';
import {
  attachReferenceResults,
  joinReferenceResults,
  createLayoutServicesRuntimeView,
  referenceResultsOf,
  layoutSourceStoreOf,
  fieldAcquisitionContextOf,
  footnoteAcquisitionWorkBudgetOf,
  paragraphAcquisitionCacheOf,
  headerFooterLayoutCacheOf,
  verticalGlyphMeasurementServiceOf,
} from './runtime-state.js';
import { attachStoryBlockLayoutAlgorithms, layoutStory as layoutSharedStory, translateStoryLayout } from './stories.js';
import { buildSectionedNoteNumbers, footnoteIdsInRetainedLines, footnoteIdsInRetainedSlice, indexNotes } from './note-reference-ownership.js';
import type {
  BodyAcquisitionLocation,
  BodyLayoutKernel,
  BodyLayoutSession,
  BodyParagraphAcquisitionInput,
} from './body-layout-kernel.js';
import { NoteCapacityExceededError, noteBandKey } from './body-layout-kernel.js';
import { NoteStack } from './note-stack.js';
import { FlowCapacityExceededError } from './flow.js';
import { projectBodyOccurrence } from './occurrence-projection.js';
import {
  SHARED_PAGE_STORY_DOMAIN, pageStoryWork, sharedPageStoryLayout, sharedPageStoryOf, sharedReferenceTexts,
} from './shared-page-story.js';
import {
  noteSeparatorOccurrence,
  placeNoteSeparatorOccurrence,
  reservedNoteSeparatorRole,
} from './reserved-note-separators.js';
import { isSelectedContinuationNotice, selectedNoteSeparatorRole } from './selected-note-separators.js';
import { sourceKey } from './source-key.js';
import type {
  ReservedNoteSeparatorDefinitionInput,
  SelectedNoteSeparatorDefinitionInput,
} from './body-layout-input.js';
import { isPageObjectSource } from './body-layout-input.js';
import {
  sectionBodyInsetPt as bodyMarginInsetPt,
  physicalSectionGeometry,
  uprightPhysicalPageFrames,
} from './context.js';
import { isAllRotatedVerticalTextDirection, isVerticalTextDirection, physicalLayoutSection, verticalLayoutSection } from './section-orientation.js';
import { gridForParagraphContext, nativeUnitMinimumBodyBand, paragraphMeasurementEnvironment, storyHoldsHorizontalLines } from './measurement-environment.js';
import { createRevisionAuthorColorResolver } from './track-changes.js';
import { BODY_STORY_CONTEXT, MAIN_BODY_STORY_CONTEXT, bodyAnchorReferenceFrames, retainedTableRecord, resolveBodyParagraphLayoutContext, uprightLineGlyphs, resolveStateParagraphLayoutContext, withTableCellStory } from './acquisition-state.js';
import { applyNumberingBodyOffset, resolveNumberingMarkerGeometry } from './numbering-marker.js';
import { projectTableColumnLayoutInput, type TableSourceAcquisitionInput } from './table-source-acquisition.js';
import {
  contentResolutionIntrinsicWidths, contentResolutionWidthsPt, measureTableIntrinsicWidths,
  resolveTableColumnWidths, spacedAutoFitContentWidthsPt,
} from './table-columns.js';
import { decideLogicalTable, type LogicalTableDecision, type TableMemberDecision } from './table-layout-decision.js';
import {
  bodyTableAcquisitionState,
  uprightBlockPaginates,
  uprightDrawingLimits,
  bodyUprightBlockLookAhead,
  keptTableLead,
  measureBodyTableEntry,
  ownerSegmentedFlowExtents,
  uprightTableFlowExtents,
  planBodyUprightBlocks,
} from './body-table-measurement.js';
import {
  finishOwnerHostLayout,
  frameBoxAt,
  ownerCarrierAnchorsToPage,
  ownerHostOccupiedBox,
  ownerHostPageAxes,
  ownerHostPageFrameBox,
  ownerSegmentInput,
  tableOwnerSegments,
} from './table-owner-runs.js';
import { solveExactTranslation, storyAnchorPageFrames, type StoryPageFrames } from './story-page-frames.js';
import { ExactConvergenceError } from './convergence.js';
import { paragraphBoxSplit, withoutFloatMoves } from './compat-profile.js';
import { LayoutInvariantError } from './diagnostics.js';
import { measureParagraphIntrinsicWidths, measureTableCellIntrinsicWidths } from './intrinsic-width.js';
import { measureParagraph } from '../paragraph-measure.js';
// ── Line-layout engine (segmentation + line-breaking + measurement) ──────────
// Body acquisition drives the pure root line-layout kernel through this
// one-directional dependency, with mutable acquisition state owned under layout/.
import { buildFont, fontClassesWithPitches, getDefaultFontSize, paragraphMarkLineHeight } from '../line-layout.js';
import type { DocGridCtx } from '../line-layout.js';
import {
  acquireRetainedTable,
  layoutTableFragment,
  tableSideRulesByRow,
  type RetainedTableAcquisition,
  type RetainedTableColumns,
  shareRotatedCellReacquisition,
  verticalCellMode,
  retainedTableAcquisitionIsReusableAcrossPages,
} from './table-acquisition.js';
import { combineAdjacentTableLayoutInputs } from './adjacent-table-layout-input.js';
import { layoutTable as layoutRetainedTableInput } from './table.js';
import {
  hasPagePlacedTableContent,
  layoutWholeTableOnPage,
  type PageDependentTableBlockRequest,
} from './table-pagination.js';
import { paragraphGapAdjustment, paragraphGapFoldOf, paragraphGapPt, type ParagraphGapFold } from './paragraph-spacing.js';
import { bottomBorderExtentPt, frameBottomBorderExtentPt, resolveParagraphBorderEdges, topBorderExtentPt, type ParagraphBorderEdges } from './paragraph-border-adjacency.js';
import {
  acquireParagraphResult,
  bodyFrameGroupFor,
  bodyParagraphBorderEdgesFor,
  type BodyFrameGroup,
} from './paragraph.js';
import { acquireRetainedFrameGroup } from './retained-frame-group.js';
import {
  anchorAxisOwnership,
  anchorCollisionBlockers,
  anchorObstacleMove,
  projectPhysicalAnchorResult,
  resizeResolvedAnchorGeometry,
  withSideMargins,
} from './anchor-resolved-geometry.js';
import { engineContinuation, sliceParagraphLayout } from './paragraph-slice.js';
import { libreOfficeProportionalLineAdmissionExtentPt, pageEdgeOverhangOf, wordFinalParagraphAdmissionExtentPt, wordGridLeadingWrapExclusionOverlaps, noteSeparatorArea, noteSeparatorRuleSpan, wordNoteSeparatorRuleDropPt, wordNoteSeparatorRuleWidthPt } from './body-pagination-compatibility.js';
import { WORD_UPRIGHT_TABLE_LEAST_ROOM_BELOW_NO_GRID_PT, WORD_UPRIGHT_TABLE_LEAST_ROOM_BELOW_PT, WORD_UPRIGHT_TABLE_TABLE_CLEARANCE_PT, WORD_UPRIGHT_TABLE_TEXT_CLEARANCE_PT, wordAutofitEmptyParagraphHasNoIntrinsicContent, wordAutofitWrappingPictureWidthPt, wordGridFrameCarrierSourceOwnsNoFlow, wordMode15CellSideInsetsPt } from './table-compatibility.js';
import type { CompleteTextBoxStoryAcquirer } from './paragraph-acquisition-options.js';
import type { UprightDrawingPin } from './body-layout-kernel.js';
import type { AnchorFloatRegistrationState, BodyAcquisitionState, BodyMeasurementContext, CompleteTextBoxStoryOwner, PhysicalAnchorFrame, RetainedTableRecord } from './acquisition-context.js';
import {
  addUprightBlockBox,
  addUprightBlockExclusion,
  addUprightPageDrawing,
  addUprightTableBox,
  emptyUprightBlockPageIndex,
  moveUprightPageDrawingsBelowTableBox,
  uprightRegistrationTableBox,
  uprightPrecedingDrawings,
  uprightBlockExclusionsAhead,
  uprightPageDrawingsNear,
  type UprightBlockPageIndex,
  type UprightBlockExclusion,
  type UprightBlockExclusionEntry,
  type UprightBlockRegistration,
  type UprightTableBoxVersions,
} from './upright-block-index.js';
import { ownedParagraphAnchorCollisions, inheritedParagraphAuthorityForReacquisition, TRANSIENT_TABLE_FINAL_FRAME_EXCLUSION_PREFIX } from './paragraph-wrap-registry.js';
import { cellParagraphAcquisition, derivedCellParagraph, joinCutParagraph, rememberCellParagraphAcquisition } from './cut-cell-paragraph.js';
import { acquireRegisteredParagraph } from './registered-paragraph-acquisition.js';
import { floatWrapsText, paragraphAnchorCollisions, paragraphWrapExclusions } from './paragraph-float-authority.js';
import { applyDrawingMLCollisionRegistryDelta, createDrawingMLCollisionRegistry, drawingMLCollisionRegistryDelta, validateDrawingMLCollisionRegistryDelta } from './drawingml-collision-registry.js';
import { resolveAnchorFrame } from './anchor-frame.js';
import { isPageLevelWrapFloat } from './anchor-classification.js';
import type { MeasurementTextContext } from './measurement-capabilities.js';
import type {
  LayoutFlowBlock,
  LayoutParagraphBlock,
  LayoutSourceStore,
  LayoutStoryBlock,
  LayoutTableBlock,
} from './layout-source-store.js';
import { isNoteSeparatorMarkerRun } from './selected-note-separators.js';
import type { ParagraphLayoutSource } from './text.js';
import type { TableLayoutSource } from './table-source-acquisition.js';
import { retainedTableFromPassMemo, retainedTablePassKey, retainTableInPassMemo } from './retained-table-pass-cache.js';
import { collectBodyFrameGroups, prepareBodyFrameMetadata } from './frame.js';
import {
  createSectionRegionCoordinateSpace,
  physicalToLogicalMatrix,
  sectionWritingMode,
  transformRect,
  uprightPhysicalExtent,
} from './coordinate-space.js';
import {
  physicalAnchorBoxToLogical,
  physicalDistToLogical,
  physicalInlineBandTopPt,
} from './upright-physical-frame.js';

export function createProductionBodyLayoutRuntime(
  source: LayoutSourceStore,
  measureContext: MeasurementTextContext | null,
  resolvedLocalFonts: Readonly<Record<string, ResolvedFontMetric>>,
  cjkFallback?: CjkLang,
) {
  prepareBodyFrameMetadata(source.blocks.body, source.documentLayoutSettings.compat);
  const model = source.acquisition;
  const bodyAcquisitionInputProjections = model.acquisitionInputs;
  const effectiveTablePositioning = model.effectiveTablePositioning;
  const publicAnchorBridge = model.publicAnchorBridge;
  const documentFontFamilyClasses = fontClassesWithPitches(
    source.fonts.familyClasses,
    source.fonts.familyPitches,
    source.fontFamilyCharsets,
    source.fonts.familyPanoses,
  );
  const concreteBodyKernelContext = Object.freeze({
    source, measureContext, resolvedLocalFonts, documentFontFamilyClasses,
    publicAnchorBridge, effectiveTablePositioning,
  });
  type ConcreteBodyKernelContext = typeof concreteBodyKernelContext;
  const anchoredImageCollisionKey = (
    imagePath: string,
    colorReplaceFrom?: string,
    duotone?: { readonly clr1: string; readonly clr2: string },
  ): string => `${imagePath}${colorReplaceFrom ? `|clr:${colorReplaceFrom}` : ''}`
    + `${duotone ? `|duo:${duotone.clr1}:${duotone.clr2}` : ''}`;
/** Fallback band when no separator paragraph supplies an advance. */
const FOOTNOTE_SEPARATOR_GAP_PT = 6;
const BODY_HOST_FLOW_PAGE_TRANSLATION = Object.freeze({ xPt: 0, yPt: 0 });

function hasPagePositionedStoryAnchor(paragraph: ParagraphLayoutSource): boolean {
  return paragraph.runs.some((run) =>
    'anchorAcquisitionInput' in run && run.anchorAcquisitionInput?.storyPagePosition === true);
}

/** A visible §17.3.1.42 top border owns space above the first line in every
 * paragraph container. Page/cell-start suppression removes authored w:before,
 * never the border's own spacing or stroke band. */
function paragraphContextWithTopBorder<T extends { readonly spaceBeforePt: number }>(
  context: T,
  paragraph: { readonly borders?: DocParagraph['borders'] },
  topEdge: ParagraphBorderEdges['top'],
  suppressSpaceBefore: boolean,
  continuing = false,
): { context: T; suppressSpaceBefore: boolean } {
  const reservePt = continuing ? 0 : topBorderExtentPt(paragraph.borders, topEdge);
  if (reservePt === 0) return { context, suppressSpaceBefore };
  return {
    context: {
      ...context,
      spaceBeforePt: (suppressSpaceBefore ? 0 : context.spaceBeforePt) + reservePt,
    },
    suppressSpaceBefore: false,
  };
}

function buildMeasureState(
  ctx: MeasurementTextContext,
  section: SectionProps,
  fontFamilyClasses: Record<string, string> = {},
  layoutSettings: DocumentLayoutSettings,
  resolvedLocalFonts: Readonly<Record<string, ResolvedFontMetric>> = {},
  layoutServices: LayoutServices,
  layoutOptions?: LayoutOptions,
  sectionFlow?: SectionFlow,
): BodyAcquisitionState {
  const sectionLayout = resolveSectionLayoutContext(layoutSettings, section, sectionFlow);
  // Acquisition always uses the document-scoped service owner supplied by the
  // private body kernel, so its text and vertical measurement capabilities have
  // one auditable lineage and fingerprint.
  const effectiveLayoutServices = layoutServices;
  return {
    ctx,
    verticalGlyphMeasurement: verticalGlyphMeasurementServiceOf(effectiveLayoutServices),
    acquisitionInputs: bodyAcquisitionInputProjections,
    // contentX/contentW carry the canonical point-space
    // current text column, and §20.4.3.4 `relativeFrom="column"` anchors
    // resolve against them (xContainer). Seeding 0 previously placed body-level
    // column anchors a full marginLeft left of their retained point-space
    // placement, so floats entered or left the wrap band during pagination
    // (PR #844 review F1; pinned by paginate-column-anchor.test.ts).
    contentX: section.marginLeft,
    contentW: section.pageWidth - section.marginLeft - section.marginRight,
    y: 0,
    pageH: section.pageHeight,
    pageIndex: 0,
    totalPages: fieldAcquisitionContextOf(effectiveLayoutServices).totalPages,
    marginLeft: section.marginLeft,
    marginRight: section.marginRight,
    // §17.6.11: the measure state's marginTop is the BODY-LEVEL body inset (|margin|).
    // Canonical per-section regions no longer read this field directly: the split
    // functions derive the region top from the threaded `tagSectionGeom` closure
    // (`bodyMarginInsetPt(tagSectionGeom().marginTop)`), matching pushTagged's
    // `bodyTopPt()` per-section convention. This body-level value is only the
    // single-section-equivalent fallback (identical when there is one section) and
    // still seeds contentW/pageH below. Never the raw sign. Identity for non-negative.
    marginTop: bodyMarginInsetPt(section.marginTop),
    marginBottom: bodyMarginInsetPt(section.marginBottom),
    pageWidth: section.pageWidth,
    floats: [],
    floatParaSeq: 0,
    layoutSettings,
    sectionLayout,
    storyContext: MAIN_BODY_STORY_CONTEXT,
    docEastAsian: layoutSettings.documentHasEastAsianText,
    fontFamilyClasses,
    resolvedLocalFonts,
    layoutServices: effectiveLayoutServices,
    retainedTableAcquisition: {
      layoutServices: (state) => state.layoutServices,
      // Measured in the main body only: cells of a header, footer, note or
      // text-box table keep the group.
      splitsChangedBorderBox: (state) => paragraphBoxSplit(
        state.layoutSettings.compat, state.storyContext?.mainBodyFlow === true),
      paragraphGapFold: (state) => paragraphGapFoldOf(state.layoutSettings.compat),
      cellWidowControl: (state) => state.layoutSettings.compat.tableMode15Geometry,
      rotatedTextSizesTable: (state) => state.layoutSettings.compat.rotatedTextSizesTable,
      rowMinimumHoldsCellMargins: (state) => !state.layoutSettings.compat.rowMinimumInsideCellMargins,
      nestedTablesRepeatHeaderRows: (state) => state.layoutSettings.compat.nestedTableHeaderRows === 'repeat',
      withFieldPage: (state, fieldPageIndex) => ({ ...state, ...fieldPageNumber(state, fieldPageIndex) }),
      tableFormat: bodyAcquisitionInputProjections.tableFormatInput,
      tableDecision: singleTableDecision,
      resolveColumns: resolveColumnWidths,
      createCellState: (state, contentWidthPt, cell, verticalMode, anchorCellMinimumHeightPt = 0 as number | null, exactRow = false) => ({
        ...withTableCellStory(tableCellOwnerState(state), tableCellFlowsHorizontally(cell), verticalMode),
        storyColumnFrame: state.storyColumnFrame ?? { xPt: state.contentX, widthPt: state.contentW },
        contentX: 0,
        contentW: contentWidthPt,
        y: 0,
        containerShading: cell.background ?? state.containerShading,
        floats: [],
        floatParaSeq: 0,
        pageAnchorPrescanned: new Set<ParagraphLayoutSource>(),
        anchorCellMinimumHeightPt,
        anchorCellSplitRow: false,
        anchorCellExactRow: exactRow,
      }),
      acquireParagraph: (
        cellState,
        paragraph,
        paragraphWidthPt,
        paragraphPath,
        flowDomainId,
        paragraphBorderEdges,
        inheritedAuthority,
        sourceRef,
        continuation,
      ) => {
        const source = sourceRef ?? {
          story: 'body' as const,
          storyInstance: 'body',
          path: [...paragraphPath],
        };
        const publicRuns = paragraph.runs.filter((run, runIndex) =>
          publicAnchorBridge(source, runIndex) !== null);
        if (publicRuns.length > 0 && !continuation) {
          // Hand-built compatibility runs have no parser anchor/host acquisition
          // facts, so their paragraph-top projection stays outside the parser
          // fixed point until the public bridge is removed.
          registerAnchorFloats(
            { ...paragraph, runs: publicRuns },
            cellState,
            cellState.y,
          );
        }
        const context = resolveStateParagraphLayoutContext(cellState, paragraph);
        const topBorder = paragraphContextWithTopBorder(
          context, paragraph, paragraphBorderEdges?.top ?? 'top', true, continuation !== undefined,
        );
        // Space before is suppressed above, so the context holds the reservation alone.
        const borderBeforePt = topBorder.suppressSpaceBefore ? 0 : topBorder.context.spaceBeforePt;
        const borderAfterPt = paragraphBorderEdges?.bottom === 'none'
          ? 0 : bottomBorderExtentPt(paragraph.borders);
        const { layout, measured } = acquireRegisteredParagraph(
          cellState,
          cellState.acquisitionInputs.paragraphAcquisitionInput(paragraph, source),
          {
            id: `${source.story}:${source.storyInstance}:${source.path.join('.')}`,
            source,
            flowDomainId,
            ordinaryFlow: true,
            context: topBorder.context,
            placement: {
              startYPt: cellState.y,
              paragraphXPt: 0,
              availableWidthPt: paragraphWidthPt,
              // No clearStopYPt: a cell's content has no block end while it
              // is measured (the row grows and pagination splits it later).
              maximumYPt: cellState.pageH,
              suppressSpaceBefore: topBorder.suppressSpaceBefore,
            },
            measurer: {
              context: cellState.ctx,
              fontFamilyClasses: cellState.fontFamilyClasses,
            },
            environment: paragraphMeasurementEnvironment(cellState),
            exclusions: paragraphWrapExclusions(cellState.floats, flowDomainId),
            anchorCollisions: paragraphAnchorCollisions(cellState.floats),
            anchorCellBounds: {
              xPt: 0,
              yPt: 0,
              widthPt: paragraphWidthPt,
              heightPt: cellState.pageH,
            },
            // `word-layout-in-cell-reference-box`
            anchorCellContentHeightPt: cellState.anchorCellMinimumHeightPt === undefined
              ? 0 : cellState.anchorCellMinimumHeightPt,
            ...(cellState.anchorCellSplitRow ? { anchorCellSplitRow: true } : {}),
            ...(cellState.anchorCellExactRow ? { anchorCellExactRow: true } : {}),
            containerShading: cellState.containerShading,
            ...(paragraphBorderEdges ? { paragraphBorderEdges } : {}),
            // WORD_PARAGRAPH_BORDER_FLOW_RESERVATION: space after adds to the border.
            trailingExtentPt: context.spaceAfterPt + borderAfterPt,
            continuesFromPrevious: continuation !== undefined,
            ...(continuation ? { sourceRangeStart: continuation.sourceRangeStart } : {}),
            // WORD_STORY_VML_PAGE_POSITION: a cell's page-positioned story
            // shape takes the real page and the enclosing story's column,
            // not the cell band of a story laid out without a page bottom.
            anchorFrames: bodyAnchorReferenceFrames(cellState),
            ...(cellState.storyColumnFrame && hasPagePositionedStoryAnchor(paragraph)
              ? { storyAnchorFrames: bodyAnchorReferenceFrames({
                  ...cellState,
                  pageH: cellState.pageH === Number.MAX_SAFE_INTEGER
                    ? cellState.sectionLayout.geometry.pageHeight : cellState.pageH,
                  contentX: cellState.storyColumnFrame.xPt,
                  contentW: cellState.storyColumnFrame.widthPt,
                }) }
              : {}),
            // Bound to the cell's own owner (its section, page and, for an
            // upright physical table, that table's physical frame).
            acquireCompleteStory: completeTextBoxStoryAcquirerFor(cellState),
            ...(cellState.cellHostFlowPageTranslationPt
              ? { hostFlowPageTranslationPt: cellState.cellHostFlowPageTranslationPt }
              : {}),
            ...textBoxStoryHostOptions(cellState, cellState.cellHostFlowPageTranslationPt),
            ...(cellState.cellParagraphAnchorReferenceDeltaPt === undefined ? {} : {
              paragraphAnchorReferenceDeltaPt: cellState.cellParagraphAnchorReferenceDeltaPt,
            }),
          },
          inheritedAuthority,
          continuation,
        );
        if (layout.lines.length > 1 || continuation) {
          rememberCellParagraphAcquisition(layout, paragraphSourceBoundaries(measured), paragraphBorderEdges);
        }
        const spaceBeforePt = continuation ? 0 : paragraph.spaceBefore;
        if (spaceBeforePt === 0 && borderBeforePt === 0 && borderAfterPt === 0) return layout;
        return derivedCellParagraph({
          ...layout,
          flowBounds: Object.freeze({
            ...layout.flowBounds,
            heightPt: layout.flowBounds.heightPt + spaceBeforePt,
          }),
          advancePt: layout.advancePt + spaceBeforePt,
          spacing: Object.freeze({
            ...layout.spacing,
            beforePt: (layout.spacing?.beforePt ?? 0) + spaceBeforePt,
            ...(borderBeforePt > 0 ? { borderBeforePt } : {}),
            ...(borderAfterPt > 0 ? { borderAfterPt } : {}),
          }),
        }, [layout]);
      },
      registerFloatingTable: (state, request) => {
        const usesTextX = !request.positioning.horzSpecified
          || (request.positioning.horzAnchor !== 'page'
            && request.positioning.horzAnchor !== 'margin');
        const usesTextY = request.positioning.vertAnchor !== 'page'
          && request.positioning.vertAnchor !== 'margin';
        // Page/margin coordinates are not final until the containing table is
        // paginated. Registering them in this cell-local acquisition state would
        // reserve a different rectangle from the later page-local paint box.
        if (!usesTextX || !usesTextY) return null;
        const pageHeightPt = state.pageH;
        const textFrame = {
          xPt: state.contentX,
          yPt: state.y,
          widthPt: state.contentW,
          heightPt: request.child.advancePt,
        };
        const box = resolveFloatingTableBoxPt(
          request.positioning,
          {
            page: {
              xPt: 0,
              yPt: 0,
              widthPt: state.pageWidth,
              heightPt: pageHeightPt,
            },
            margin: {
              xPt: state.marginLeft,
              yPt: state.marginTop,
              widthPt: Math.max(0, state.pageWidth - state.marginLeft - state.marginRight),
              heightPt: Math.max(0, pageHeightPt - state.marginTop - state.marginBottom),
            },
            text: textFrame,
          },
          request.child.columnWidthsPt.reduce((sum, width) => sum + width, 0),
          request.child.advancePt,
        );
        const registered = pushFloatRect(state, {
          x: box.x,
          y: box.y,
          w: box.w,
          h: box.h,
          dl: request.positioning.leftFromTextPt,
          dr: request.positioning.rightFromTextPt,
          dt: request.positioning.topFromTextPt,
          db: request.positioning.bottomFromTextPt,
          kind: 'table',
          mode: 'square',
          side: 'bothSides',
          imageKey: '',
          paraId: state.floatParaSeq++,
          avoidOverlap: true,
          tableOverlap: request.overlap,
        });
        return Object.freeze({
          xPt: registered.imageX - textFrame.xPt,
          yPt: registered.imageY - textFrame.yPt,
        });
      },
      advanceState: (state, advancePt) => {
        state.y += advancePt;
      },
    },
    retainedTablesBySourceIndex: new Map<number, RetainedTableRecord>(),
    currentDateMs: layoutOptions?.currentDateMs,
    showTrackedChanges: layoutOptions?.showTrackedChanges,
    kinsoku: layoutSettings.kinsoku,
    defaultTabPt: layoutSettings.defaultTabPt,
    // ECMA-376 §17.6.20 + §20.4.3.x (issue #988 ②, Codex review F1): for a
    // vertical (tbRl) section — `section` is the SWAPPED logical geometry — the
    // acquisition must resolve DrawingML anchors against the same physical page
    // retained paint uses (`resolveAnchorBox`/`resolveShapeBox` key their
    // physical branch on `verticalPhys`), otherwise a wrapped shape's exclusion
    // band is reserved at the raw logical rectangle during pagination while the
    // retained paint uses the physical projection — diverging page assignment.
    // `writingMode` names the section frame whose matrix maps between them.
    // The direction flags are getters on the current `sectionLayout`, so they
    // follow each owner section. An all-rotated `btLr` section (including a
    // bottomToTop section flow) keeps horizontal glyph metrics through
    // `verticalAllRotated`; only upright-vertical sections plan vertical
    // glyphs. The physical anchor frame is seeded here from the section this
    // state is built from and rebuilt from each acquisition location's own
    // section (`applyBodyAcquisitionLocationTo`, issue #1000), so a mid-body
    // section's anchors resolve against ITS OWN physical frame.
    get verticalCJK() {
      return isVerticalTextDirection(this.sectionLayout.textDirection);
    },
    get verticalAllRotated() {
      return isVerticalTextDirection(this.sectionLayout.textDirection)
        && isAllRotatedVerticalTextDirection(this.sectionLayout.textDirection);
    },
    verticalPhys: physicalAnchorFrameOf(sectionLayout),
  };
}

/** Physical page frame of one section context for DrawingML anchors and
 * upright tables, derived only from that context: its logical page box is
 * un-swapped with its own frame's matrix (sectionWritingMode, so a section
 * flow fact selects its canonical frame). Horizontal contexts have no frame. */
function physicalAnchorFrameOf(
  section: DeepReadonly<SectionLayoutContext>,
): PhysicalAnchorFrame | undefined {
  if (!isVerticalTextDirection(section.textDirection)) return undefined;
  const writingMode = sectionWritingMode(section);
  const phys = physicalSectionGeometry(section.geometry, writingMode);
  return {
    pageWidth: phys.pageWidth,
    pageHeight: phys.pageHeight,
    marginLeft: phys.marginLeft,
    marginRight: phys.marginRight,
    marginTop: bodyMarginInsetPt(phys.marginTop),
    marginBottom: bodyMarginInsetPt(phys.marginBottom),
    writingMode,
  };
}

function ordinaryAcquisitionInputForAdjacentGroup(
  group: ReturnType<typeof combineAdjacentTableLayoutInputs>,
): TableLayoutInput {
  const noEdges = Object.freeze({
    top: null,
    right: null,
    bottom: null,
    left: null,
    insideH: null,
    insideV: null,
  });
  return Object.freeze({
    kind: 'table',
    id: group.id,
    source: group.source,
    flowDomainId: group.flowDomainId,
    ordinaryFlow: true,
    alignment: group.alignment,
    indentPt: group.indentPt,
    bidiVisual: group.bidiVisual,
    columnWidthsPt: group.columnWidthsPt,
    columnWidthKeys: group.columnWidthKeys,
    borders: noEdges,
    rows: Object.freeze(
      group.rows.map((row) =>
        Object.freeze({
          ...row,
          // §17.4.37 gives every authored member table ownership of its own outer
          // border layer; the union grid carries that folded layer per source row.
          exceptionBorders: row.sourceTableEdges,
        }),
      ),
    ),
  });
}
function sourceElement(sourceStore: LayoutSourceStore, ref: SourceRef): LayoutFlowBlock {
  if (ref.story !== 'body' || ref.storyInstance !== 'body' || ref.path.length !== 1) {
    throw new Error('Body acquisition requires a top-level body source');
  }
  const element = sourceStore.blocks.resolve(ref);
  if (!element || (element.type !== 'paragraph' && element.type !== 'table')) {
    throw new Error(`Body source does not identify a flow block: ${ref.path.join('.')}`);
  }
  return element;
}
function nestedSourceElement(sourceStore: LayoutSourceStore, ref: SourceRef): LayoutFlowBlock {
  return sourceStore.blocks.resolve(ref);
}

/** Whether every table cell enclosing the block at `ref` in its story flows
 * horizontally (tableCellFlowsHorizontally), read from the source path
 * (table, row, cell, block, ...) so re-acquisition restates the same
 * WORD_JUSTIFICATION_PUNCTUATION_HANG admission as the first acquisition,
 * whichever pagination path asks for it. */
function sourceCellChainFlowsHorizontally(sourceStore: LayoutSourceStore, ref: SourceRef): boolean {
  for (let depth = 0; depth + 3 < ref.path.length; depth += 3) {
    const table = sourceStore.blocks.resolve({ ...ref, path: ref.path.slice(0, depth + 1) });
    if (table.type !== 'table') return false;
    const cell = table.rows[ref.path[depth + 1]!]?.cells[ref.path[depth + 2]!];
    if (!cell || !tableCellFlowsHorizontally(cell)) return false;
  }
  return true;
}
  /** Body acquisition stays at the kernel adapter because it resolves renderer
   * state into retained paragraph inputs; layout-owned projections below it
   * receive only immutable structural values. */
function acquireBodyParagraphAtLocation(
  state: BodyAcquisitionState,
  paragraph: LayoutParagraphBlock,
  source: SourceRef,
  location: BodyAcquisitionLocation,
  availableInlineExtentPt: number,
  suppressSpaceBefore: boolean,
  continuation: BodyParagraphAcquisitionInput['continuation'] = Object.freeze({
    boundary: null,
  }),
  retainedAnchorCollisions?: readonly DrawingMLCollisionEntryPt[],
  deferredAnchorOccurrenceIds?: readonly string[],
  hostAnchorLiftsPt?: readonly (readonly [string, number])[],
  plannedUprightTableBoxes?: readonly LayoutRect[],
  foldedSpaceBeforePt = 0,
) {
  const edges = bodyParagraphBorderEdgesFor(paragraph) ?? {
    top: 'top' as const,
    bottom: 'bottom' as const,
  };
  const ownContext = resolveBodyParagraphLayoutContext(state, paragraph);
  const context = foldedSpaceBeforePt > 0
    ? { ...ownContext, spaceBeforePt: Math.max(0, ownContext.spaceBeforePt - foldedSpaceBeforePt) } : ownContext;
  // WORD_DROP_CAP_ANCHOR: a cap in the page margin keeps no text out.
  const exclusions = paragraphWrapExclusions(state.floats.filter((float) => !float.dropCap
    || float.xRight > location.availableBounds.xPt + FLOAT_OVERLAP_EPS), location.flowDomainId);
  const sourceStore = state.layoutServices && layoutSourceStoreOf(state.layoutServices);
  const minimumBand = sourceStore && nativeUnitMinimumBodyBand(sourceStore,
    state.sectionLayout, state.storyContext, paragraph, context,
    availableInlineExtentPt, exclusions.length !== 0);
  const measurementEnvironment = paragraphMeasurementEnvironment(state);
  const environment = minimumBand === undefined ? measurementEnvironment : {
    ...measurementEnvironment, nativeUnitMinimumBandPt: minimumBand,
  };
  const topBorder = paragraphContextWithTopBorder(
    context,
    paragraph,
    edges.top,
    suppressSpaceBefore,
    continuation.boundary !== null,
  );
  return acquireParagraphResult(
    paragraph,
    {
      id: `${source.story}:${source.storyInstance}:${source.path.join('.')}`,
      source,
      flowDomainId: location.flowDomainId,
      ordinaryFlow: true,
      context: topBorder.context,
      placement: {
        startYPt: state.y,
        paragraphXPt: location.availableBounds.xPt,
        availableWidthPt: availableInlineExtentPt,
        maximumYPt: state.pageH,
        // The active body/column region's usable end, as the paginator
        // computes it (block end less the footnote reserve).
        clearStopYPt: location.availableBounds.yPt + location.availableBounds.heightPt,
        ...(location.opensPageColumn && (exclusions.length > 0 || paragraph.runs.some((run) => run.type === 'anchorHost'))
          ? { columnEndYPt: location.availableBounds.yPt + location.availableBounds.heightPt } : {}),
        suppressSpaceBefore: topBorder.suppressSpaceBefore,
        ...(paragraph.keepLines ? {
          keepsLinesInStrip: location.opensPageColumn ? 'afterFirst' as const : { pageExtentPt: location.pageExtentPt },
        } : {}),
      },
      measurer: { context: state.ctx, fontFamilyClasses: state.fontFamilyClasses },
      environment,
      exclusions,
      anchorCollisions: retainedAnchorCollisions ?? paragraphAnchorCollisions(state.floats),
      // `word-vertical-section-upright-block-table`: a wrapped drawing lies
      // below the upright tables in place when its paragraph is laid out
      // (AnchorReflowMoves).
      // In a section that lays block tables out upright every body
      // paragraph places its drawings this way, also where no table is in
      // place yet, as the page-start prescan does (prescanBodyPageAnchors).
      ...(source.path.length === 1
        && ((state.uprightBlockIndex && state.uprightBlockIndex.tableCount > 0) || plannedUprightTableBoxes
          || (state.verticalPhys && uprightBlockPaginates(state.verticalPhys)))
        && paragraph.runs.some((run) => run.type === 'anchorHost')
        ? {
            uprightTables: {
              index: state.uprightBlockIndex,
              ...(plannedUprightTableBoxes ? { planned: plannedUprightTableBoxes } : {}),
              clearancePt: WORD_UPRIGHT_TABLE_TEXT_CLEARANCE_PT,
            },
          }
        : {}),
      containerShading: state.containerShading,
      paragraphBorderEdges: edges,
      // WORD_PARAGRAPH_BORDER_FLOW_RESERVATION: space after adds to the border.
      trailingExtentPt: context.spaceAfterPt + (
        edges.bottom === 'none' ? 0 : bottomBorderExtentPt(paragraph.borders)),
      continuesFromPrevious: continuation.boundary !== null,
      ...(continuation.sourceRangeStart === undefined
        ? {}
        : {
            sourceRangeStart: continuation.sourceRangeStart,
          }),
      ...(continuation.boundary === null ? {}
        // A page and a fresh one, along either axis.
        : { continuedExtentPt: 2 * Math.max(state.pageWidth, state.pageH) }),
      anchorFrames: bodyAnchorReferenceFrames(state),
      ...(location.anchorMargins ? { pageOpeningMargins: location.anchorMargins } : {}),
      ...(hasPagePositionedStoryAnchor(paragraph)
        ? { storyAnchorMarginBottomPt: location.availableBounds.yPt + location.availableBounds.heightPt }
        : {}),
      ...(environment.showTrackedChanges && paragraph.carriedAnchorRuns?.length
        ? { carriedNoteMarginBottomPt: location.availableBounds.yPt + location.availableBounds.heightPt }
        : {}),
      acquireCompleteStory: completeTextBoxStoryAcquirerFor(state),
      // Body paragraphs are acquired at their page position.
      hostFlowPageTranslationPt: BODY_HOST_FLOW_PAGE_TRANSLATION,
      ...(state.frozenAnchorFrames && state.frozenAnchorFrames.size > 0
        ? { frozenAnchorFrames: state.frozenAnchorFrames }
        : {}),
      ...(deferredAnchorOccurrenceIds && deferredAnchorOccurrenceIds.length > 0
        ? { deferredAnchorOccurrenceIds: new Set(deferredAnchorOccurrenceIds) }
        : {}),
      ...(hostAnchorLiftsPt && hostAnchorLiftsPt.length > 0
        ? { hostAnchorLiftsPt: new Map(hostAnchorLiftsPt) }
        : {}),
      ...(source.path.length === 1 && state.pinnedAnchorFrames && state.pinnedAnchorFrames.size > 0
        ? { pinnedAnchorFrames: state.pinnedAnchorFrames }
        : {}),
    },
    continuation.boundary === null
      ? undefined
      : {
          boundary: continuation.boundary,
        },
  );
}

/** A header/footer root paragraph the story places on the page: a frame
 * anchored to the page or margin, not a drop cap (layoutBodyStory). */
function isPagePlacedStoryFrameSource(block: LayoutStoryBlock): boolean {
  return block.type === 'paragraph' && block.framePr !== undefined && block.framePr !== null
    && (block.framePr.vAnchor === 'page' || block.framePr.vAnchor === 'margin')
    && block.framePr.dropCap === 'none';
}

function bodyStoryRoot(source: LayoutSourceStore, ref: SourceRef): readonly LayoutStoryBlock[] {
  if (ref.path.length !== 0) {
    throw new Error('Story acquisition requires a story-root source');
  }
  return source.blocks.storyRoot(ref);
}

function bodyStoryElement(source: LayoutSourceStore, sourceRef: SourceRef): LayoutFlowBlock {
  if (sourceRef.path.length === 0 || (sourceRef.path.length - 1) % 3 !== 0) {
    throw new Error('Story block acquisition requires a canonical source path');
  }
  return source.blocks.resolve(sourceRef);
}

interface BodyStoryAcquisitionContext {
  readonly state: BodyAcquisitionState;
  readonly services: LayoutServices;
  /** The session's story layouts under explicit admission
   * (acquireBodyStoryLayout). A reserved separator root keeps one active
   * acquisition context (at most six roots); its page occurrences are
   * projections, never per-page copies. */
  readonly storyLayoutCache: StoryLayoutCache;
  /** Whether every page that a note continues on can share its layout. */
  readonly noteSourceReuse: WeakMap<object, boolean>;
  readonly source: LayoutSourceStore;
  readonly publicAnchorBridge: typeof publicAnchorBridge;
  readonly headerFooterContext: string;
}

/**
 * Host-chain options of a paragraph in a text box story or in a cell of one
 * of its tables (story-page-frames.ts): the page frames the story's
 * page-owned anchor axes keep, reached by the paragraph's translation into
 * the story (none at its root; a cell's position, once its table's
 * pagination states it) plus the story's own flow shift. Without either, its
 * drawings' text box stories have no page frames, so their page-placed
 * content keeps its acquisition.
 */
function textBoxStoryHostOptions(
  state: Pick<BodyAcquisitionState, 'textBoxStoryHostFrames'>,
  inStoryPt: Readonly<{ xPt: number; yPt: number; cellContentTopPt?: number }> | undefined,
): Readonly<{
  hostPageFrames?: StoryPageFrames | null;
  hostFlowPageTranslationPt?: Readonly<{ xPt: number; yPt: number; cellContentTopPt?: number }>;
}> {
  const chain = state.textBoxStoryHostFrames;
  if (chain === undefined) return {};
  if (chain === null || !inStoryPt) return { hostPageFrames: null };
  return {
    hostPageFrames: chain.frames,
    hostFlowPageTranslationPt: Object.freeze({
      xPt: inStoryPt.xPt + chain.flowPt.xPt,
      yPt: inStoryPt.yPt + chain.flowPt.yPt,
      ...(inStoryPt.cellContentTopPt === undefined ? {} : {
        cellContentTopPt: inStoryPt.cellContentTopPt + chain.flowPt.yPt,
      }),
    }),
  };
}

/** Acquire one retained story from immutable source and session-owned context. */
function acquireBodyStoryLayout(
  dependencies: BodyStoryAcquisitionContext,
  requested: import('./body-layout-kernel.js').StoryLayoutAcquisitionInput,
): StoryLayout {
  const { source, services } = dependencies;
  const root = bodyStoryRoot(source, requested.source);
  // `pagePlacedFrameWrap: false` changes only a footer holding page-placed
  // frames or positioned tables; for any other story it is the ordinary request, and acquires
  // (and caches) as one.
  const request = requested.pagePlacedFrameWrap === false
    && !(requested.source.story === 'footer' && root.some((block) => isPagePlacedStoryFrameSource(block)
      || (block.type === 'table' && source.acquisition.effectiveTablePositioning(block) !== null)))
    ? (({ pagePlacedFrameWrap: _unused, ...ordinary }) => ordinary)(requested)
    : requested;
  // A reserved or DOCX selected separator root is a shared source
  // definition, not a numbered (continued) note: it has no number and no note
  // cursor. Without fields it has no page-dependent content, so one
  // acquisition per width/section/font context serves every page occurrence.
  const reservedRole = reservedNoteSeparatorRole(request.source)
    ?? selectedNoteSeparatorRole(request.source)
    ?? (isSelectedContinuationNotice(request.source) ? 'continuationNotice' as const : undefined);
  const overflowingNote = (request.source.story === 'footnote' || request.source.story === 'endnote')
    && noteOverflowAllowed(services, request.source.story, [request.source.storyInstance]);
  const recoverySource = overflowingNote ? request.source : noteRecoveryOwnerOf(services);
  // Notes containing only ordinary text, inline drawings and in-flow tables
  // share acquisition across equal-width pages. Other continued stories are
  // page-local and must not retain a full copy for every destination page in
  // this session cache.
  const continuedNote = reservedRole === undefined
    && (request.source.story === 'endnote'
      || (request.source.story === 'footnote'
        && (overflowingNote || services.allowFootnoteContinuation === true || request.container.capacity === 'unbounded')));
  const workBudget = recoverySource !== undefined || continuedNote || (reservedRole !== undefined
    && (request.source.story === 'endnote' || services.allowFootnoteContinuation === true))
    ? footnoteAcquisitionWorkBudgetOf(services) : undefined;
  if (continuedNote && !workBudget) throw new Error('Footnote acquisition requires a pagination work budget');
  const charge = (input: object) => {
    if (!workBudget) return;
    if (recoverySource) {
      const policy = noteOverflowPolicyOf(services);
      if (overflowingNote) policy?.registerSource(recoverySource, workBudget.sourceUnits(root));
      // Source traversal copies immutable string references. Shaping below
      // pays for the characters it actually processes, including retries;
      // charging their full length here too would count that work twice.
      policy?.chargeSourceTraversal(recoverySource, input);
    }
    workBudget.charge(input);
  };
  let reusableNote = continuedNote && dependencies.noteSourceReuse.get(root);
  if (continuedNote && reusableNote === undefined) {
    workBudget?.sourceUnits(root);
    // Frames, anchored drawings and positioned tables are placed on their
    // page. A plain table is as independent of it as a plain paragraph, and a
    // PAGE field of a note shows the page of the note's reference on every
    // page that the note continues on (`fields` below). A text box is laid out
    // for its own page, so a field in it is not shared.
    const reusableBlock = (element: LayoutStoryBlock
      | TableLayoutSource['rows'][number]['cells'][number]['content'][number], inTextBox: boolean): boolean => {
      if (element.type === 'paragraph') return !element.framePr
        && element.runs.every(run => run.type === 'text' || (run.type === 'field' && !inTextBox)
          || (isInlineDrawingRun(run) && !('textBoxInput' in run && run.textBoxInput?.kind === 'complete'
            && !bodyStoryRoot(source, run.textBoxInput.source).every(block => reusableBlock(block, true)))));
      return element.type === 'table' && !source.acquisition.effectiveTablePositioning(element)
        && element.rows.every(row => row.cells.every(cell => cell.content.every(block => reusableBlock(block, inTextBox))));
    };
    reusableNote = root.every(block => reusableBlock(block, false));
    dependencies.noteSourceReuse.set(root, reusableNote);
  }
  // A note wrapped around its page's upright blocks is laid out for that
  // page position alone (StoryLayoutAcquisitionInput.uprightExclusions).
  if (request.uprightExclusions?.length) reusableNote = false;
  // These epochs hold no frames or anchors, so band/page frames cannot change
  // their acquisition. All other stories keep their page and placement facts
  // in the cache key.
  // A separator story holding a field (PAGE, §17.16.5.44; NUMPAGES) reads
  // its destination page and the page count, so each page acquires its own
  // occurrence, keyed by that field context.
  const separatorFields = reservedRole !== undefined && root.some((block) =>
    block.type === 'paragraph' && block.runs.some((run) => run.type === 'field'));
  const sharedAcquisition = reusableNote
    || (reservedRole !== undefined && !separatorFields && !request.uprightExclusions?.length);
  const runtime = paragraphAcquisitionCacheOf(services);
  const field = fieldAcquisitionContextOf(services);
  const pageField = field.resolveDestinationPage?.(request.pageIndex);
  // The texts of a pass are one immutable object with an entry for each
  // reference of the document: a key names it and does not repeat it.
  const resultsKey = (results: typeof field.references) =>
    results && runtime ? runtime.objectIdentity(results) : results ?? null;
  const pageLocalNote = continuedNote && !reusableNote;
  // Each trial height of a page's note area asks again for the same rest of a
  // note in every note column, below its separator or at its top: the latest
  // layout is kept for each of these places.
  const latestNote = continuedNote && (pageLocalNote || request.sourceStart !== undefined);
  const occurrencePage = latestNote ? { xPt: request.container.bounds.xPt, yPt: request.container.bounds.yPt }
    : sharedAcquisition ? null : request.pageIndex;
  const occurrence = JSON.stringify(overflowingNote
    ? [request.source, occurrencePage, 'overflow']
    : [request.source, occurrencePage]);
  const fields = separatorFields ? [field.totalPages, pageField ?? null, dependencies.state.pageNumberFormat ?? null]
    : reusableNote && noteHasPageNumber(root) ? [field.totalPages,
      request.pageNumber?.displayNumber ?? pageField?.displayPageNumber ?? request.pageIndex + 1,
      request.pageNumber?.format ?? pageField?.pageNumberFormat ?? dependencies.state.pageNumberFormat ?? null] : null;
  const placement = JSON.stringify({
    ...(pageLocalNote ? { pageLocal: [request.pageIndex, request.pageNumber ?? pageField ?? null, field.totalPages, dependencies.state.pageNumberFormat ?? null] } : {}),
    section: request.section,
    container: sharedAcquisition ? { ...request.container, id: null } : request.container,
    band: sharedAcquisition ? null : request.bandTranslationPt ?? null,
    pageFrames: sharedAcquisition ? null : request.pageFrames ?? null,
    sourceStart: request.sourceStart ?? null,
    upright: request.uprightExclusions?.length ? request.uprightExclusions : null,
    ...(request.references ? { references: resultsKey(request.references) } : {}),
    fields,
  });
  const pageStoryCache = (request.source.story === 'header' || request.source.story === 'footer')
    ? headerFooterLayoutCacheOf(services) : undefined;
  if (request.source.story === 'header' || request.source.story === 'footer'
    || request.source.story === 'footnote' || request.source.story === 'endnote') {
    // Admit at the acquisition boundary, before either trial or descendant
    // paragraph debits. Preview, reserve and final composition share this seam;
    // a caller cannot latch exhaustion before its selected story is credited.
    // This includes whole notes reacquired on continuation destinations and
    // separator stories. Text boxes belong to their selecting story closure
    // (or body U), so detached acquisition must not mint a second credit.
    runtime?.workBudget.admitPageStories(
      request.pageStoryOwner ?? sourceKey(request.source), request.pageIndex, [request.source],
    );
  }
  if (pageStoryCache && runtime && requested.acrossPages) {
    const shared = sharedPageStoryOf(source, request.source, root);
    if (shared) {
      const {
        source: _source, pageIndex: _pageIndex, pageNumber: _pageNumber, pageStoryOwner: _owner,
        references: _references, container: { id: _id, ...container }, ...placed
      } = request;
      // The key names every input of the layout but the page, whose field texts
      // are all that a story of plain flow content takes from it.
      const key = JSON.stringify([
        'shared', dependencies.headerFooterContext, placed, container,
        shared.showsPageNumber ? [
          request.pageNumber?.displayNumber ?? pageField?.displayPageNumber ?? request.pageIndex + 1,
          request.pageNumber?.format ?? pageField?.pageNumberFormat ?? dependencies.state.pageNumberFormat ?? null,
        ] : null,
        shared.showsPageCount ? field.totalPages : null,
        sharedReferenceTexts(shared, request.references
          ? joinReferenceResults(field.references, request.references) : field.references),
      ]);
      return sharedPageStoryLayout(runtime, shared, key, () => pageStoryCache.layout({
        occurrence: `shared:${runtime.objectIdentity(shared)}:${key}`, placement: '', trial: false, retention: 'session',
      }, () => layoutBodyStory(dependencies, {
        ...request, source: shared.source, container: { ...request.container, id: SHARED_PAGE_STORY_DOMAIN },
      }, shared.root, false)));
    }
  }
  // Source identity fixes settings/styles/revisions, numbering definitions,
  // resources and the anchor bridge. Context fixes options, exact service
  // generations and note facts; request preserves every section/container/band/
  // frame fact (including absent versus explicit zero). Physical page/source
  // identities keep retained occurrence IDs page-local. NUMPAGES is deliberately
  // keyed even for field-free stories: no dependency inference is made here.
  const pageStoryOccurrence = pageStoryCache && runtime ? JSON.stringify([
    runtime.objectIdentity(source), runtime.objectIdentity(root), request.source, request.pageIndex,
  ]) : occurrence;
  const pageStoryPlacement = pageStoryCache ? JSON.stringify([
    dependencies.headerFooterContext, request, field.totalPages,
    // Descendant audit: root paragraphs/frames, recursive table cells and
    // compatibility shapes inherit the candidate's explicit numbering. Complete
    // text boxes (including boxes in cells/other boxes) reopen a detached root
    // with the same physical page but NO explicit pageNumber. They read this
    // raw destination context and the session format fallback instead. Keep
    // those inputs independently: parent overrides must never mask descendant
    // dependencies, including absent-to-resolved context with fixed NUMPAGES.
    // Story tables are laid out whole on this page; no descendant advances it.
    // Note numbers/settings are source-fixed in headerFooterContext; a header,
    // footer or text-box root has no numbered-note reference of its own.
    pageField ?? null, dependencies.state.pageNumberFormat ?? null,
    // PAGEREF texts of this pass (request.references has the page's own).
    resultsKey(field.references),
  ]) : placement;
  const acquire = (): StoryLayout => {
    // This ledger is shared by all passes/service views of this pagination,
    // rather than this shorter-lived concrete acquisition session. Debit
    // every miss before destination-field resolution, shaping, geometry or
    // resource acquisition; cache hits are free.
    charge(root);
    return layoutBodyStory(dependencies, request, root, reservedRole !== undefined);
  };
  // A page's note area asks for the same note in every column and below or
  // without a separator, and each pass over the pages asks again. A note of
  // plain paragraphs is laid out once for its width and its page numbers, and
  // the other places move that layout.
  const acquireNote = (): StoryLayout => {
    const { widthPt, xPt, yPt } = request.container.bounds;
    // The PAGEREF texts belong to a pass, and this layout outlives it.
    const key = JSON.stringify(['note', dependencies.headerFooterContext, request.section, widthPt, fields,
      resultsKey(field.references)]);
    const known = runtime!.get(root, key) as StoryLayout | undefined;
    // The allowance of a recovered note is measured by its source.
    if (overflowingNote) noteOverflowPolicyOf(services)?.registerSource(request.source, workBudget!.sourceUnits(root));
    if (known) return movedNoteStory(known, { xPt: xPt - known.flowBounds.xPt, yPt: yPt - known.flowBounds.yPt });
    const story = acquire();
    runtime!.set(root, key, story);
    return story;
  };
  return (pageStoryCache ?? dependencies.storyLayoutCache).layout({
    occurrence: pageStoryOccurrence,
    placement: pageStoryPlacement,
    trial: !sharedAcquisition
      && (request.bandTranslationPt !== undefined || request.pageFrames !== undefined),
    // Replace, never accumulate, a separator root's context or a
    // destination-dependent full continued note.
    // Reflow candidates replace their prior suffix rather than retaining a
    // full suffix for every source cut. Equal-width whole-note acquisitions
    // keep their existing shared cache.
    retention: reservedRole !== undefined || request.sourceStart !== undefined || pageLocalNote
      ? 'latest' : 'session',
  }, runtime && reusableNote && !latestNote && root.every(block => block.type === 'paragraph')
    ? acquireNote : acquire);
}

/** A placed positioned table of a header or footer root (placeStoryTable). */
type PlacedStoryTable = Readonly<{ layout: TableLayout; registered: FloatRect; pagePlaced: boolean }>;

/** The layout of a note of plain paragraphs in another place. */
function movedNoteStory(story: StoryLayout, delta: Readonly<{ xPt: number; yPt: number }>): StoryLayout {
  if (delta.xPt === 0 && delta.yPt === 0) return story;
  const moved = translateStoryLayout(story, delta);
  return deepFreezePlainDataWithFrozenAliases({ ...moved, blocks: Object.freeze(moved.blocks.map((block, index) =>
    deepFreezePlainDataWithFrozenAliases(block, story.blocks[index]!))) }, story);
}

/** The one story layout algorithm behind {@link acquireBodyStoryLayout}'s
 * cache admission; it never reads or writes a cache itself. */
function layoutBodyStory(
  dependencies: BodyStoryAcquisitionContext,
  request: import('./body-layout-kernel.js').StoryLayoutAcquisitionInput,
  root: readonly LayoutStoryBlock[],
  separatorRoot: boolean,
  /** Text-anchored tables that keep the place an earlier layout gave them. */
  settledTables?: ReadonlyMap<string, PlacedStoryTable>,
): StoryLayout {
  const { source, state, services, publicAnchorBridge } = dependencies;
  if (request.source.story === 'header' || request.source.story === 'footer') pageStoryWork.layouts += 1;
  const start = request.sourceStart;
  if (start && (separatorRoot || (request.source.story !== 'footnote' && request.source.story !== 'endnote')
    || !Number.isSafeInteger(start.blockIndex) || start.blockIndex < 0
    || (root[start.blockIndex]?.type !== 'paragraph'
      && !(root[start.blockIndex]?.type === 'table' && start.paragraph.boundary === null
        && noteOverflowAllowed(services, request.source.story, [request.source.storyInstance]))))) {
    throw new Error('A note continuation must name an original root paragraph or admitted table boundary');
  }
  const noteReferenceNumber =
    !separatorRoot
      && (request.source.story === 'footnote' || request.source.story === 'endnote')
      ? state.noteNumbers?.get(`${request.source.story}:${request.source.storyInstance}`)
      : undefined;
  // The note's own *Ref mark takes the note's section format.
  const noteStoryFormat = noteReferenceNumber !== undefined
    ? state.noteNumbering?.formats?.get(`${request.source.story}:${request.source.storyInstance}`)
    : undefined;
  const fieldContext = fieldAcquisitionContextOf(services);
  const pageFieldContext = fieldContext.resolveDestinationPage?.(request.pageIndex);
  const storyVertical = isVerticalTextDirection(request.section.textDirection);
  const candidate: BodyAcquisitionState = {
    ...state,
    sectionLayout: request.section as SectionLayoutContext,
    pageIndex: request.pageIndex,
    totalPages: fieldContext.totalPages,
    displayPageNumber: request.pageNumber?.displayNumber ?? pageFieldContext?.displayPageNumber ?? request.pageIndex + 1,
    pageNumberFormat: request.pageNumber?.format ?? pageFieldContext?.pageNumberFormat ?? state.pageNumberFormat,
    pageWidth: request.section.geometry.pageWidth,
    // A note band's unbounded flow has no page frame of its own. A page
    // story with unbounded flow (a header or footer, which §17.10 does not
    // bound, or a producer page object's header-class story) keeps its
    // physical page, which its page- and margin-positioned content resolves
    // against.
    pageH:
      request.container.capacity === 'unbounded'
        && request.container.kind !== 'header' && request.container.kind !== 'footer'
        ? Number.MAX_SAFE_INTEGER
        : request.section.geometry.pageHeight,
    marginLeft: request.section.geometry.marginLeft,
    marginRight: request.section.geometry.marginRight,
    marginTop: bodyMarginInsetPt(request.section.geometry.marginTop),
    marginBottom: bodyMarginInsetPt(request.section.geometry.marginBottom),
    contentX: request.container.bounds.xPt,
    contentW: request.container.bounds.widthPt,
    y: request.container.bounds.yPt,
    floats: [],
    floatParaSeq: 0,
    retainedTablesBySourceIndex: new Map(),
    pageAnchorPrescanned: new Set<ParagraphLayoutSource>(),
    noteReferenceNumber,
    ...(noteStoryFormat !== undefined && state.noteNumbering ? {
      noteNumbering: {
        ...state.noteNumbering,
        [request.source.story as 'footnote' | 'endnote']: { format: noteStoryFormat, start: 1 },
      },
    } : {}),
    verticalCJK: storyVertical,
    verticalAllRotated:
      storyVertical && isAllRotatedVerticalTextDirection(request.section.textDirection),
    // The story's own section supplies its frame (none when horizontal).
    verticalPhys: physicalAnchorFrameOf(request.section),
    storyContext: {
      story: request.source.story,
      containers: [],
      lineNumberingEligible: false,
      ...(request.container.quarterTurned ? { quarterTurned: true } : {}),
      ...(request.container.withinRotatedFrame ? { withinRotatedFrame: true } : {}),
      ...(request.container.verticalFrameLines ? { verticalFrameLines: request.container.verticalFrameLines } : {}),
      ...(textBoxStoryHostedByHeaderFooter(request.source) ? { headerFooterHosted: true as const } : {}),
      // WORD_JUSTIFICATION_PUNCTUATION_HANG: Word matches the main body in a
      // header and a footnote (blk-0898-cjk-kincell); an unturned text box
      // hangs none; footers, endnotes, note separators and turned text
      // boxes are unmeasured.
      ...(!separatorRoot && (request.source.story === 'header' || request.source.story === 'footnote')
        ? { closingMarkHangAdmitted: true as const } : {}),
      ...(request.source.story === 'textbox' && !request.container.quarterTurned
        && !request.container.withinRotatedFrame ? { closingMarkHangAdmitted: 'none' as const } : {}),
    },
  };
  preRegisterPageFloats(root, request.sourceStart?.blockIndex ?? 0, candidate);
  const recoveryPolicy = noteOverflowAllowed(services, request.source.story as 'footnote' | 'endnote', [request.source.storyInstance])
    ? noteOverflowPolicyOf(services) : undefined;
  const storyServices = createLayoutServicesRuntimeView(services, {
    ...(request.container.quarterTurnMath ? { math: quarterTurnMathMetadataService(services.math) } : {}),
    // Debit each shaping request, including counterfactual line fits and
    // nested cell paragraphs, before invoking the shared text authority.
    ...(recoveryPolicy ? { text: recoveryPolicy.textServiceFor(request.source, services.text) } : {}),
  });
  if (recoveryPolicy) attachNoteRecoveryOwner(storyServices, request.source);
  if (request.references) {
    attachReferenceResults(storyServices, joinReferenceResults(fieldContext.references, request.references));
  }
  candidate.layoutServices = storyServices;
  // Content only a page position places (header/footer root hosts, the
  // positioned tables of story tables) resolves against the destination
  // page's bands. With the composer's band translation known before layout,
  // it is placed through that translation below. A story given its page
  // frames in its own coordinates (a text box) places it there: it is story
  // content for every later transform, so the band is the identity.
  const storyFramed = request.pageFrames !== undefined;
  const band = request.bandTranslationPt ?? (storyFramed ? Object.freeze({ xPt: 0, yPt: 0 }) : undefined);
  // WORD_HEADER_ANCHOR_WRAP: how a paragraph states the drawings of its header or footer.
  const { headerTextOverDrawings } = state.layoutSettings.compat;
  const headerWrap = request.source.story !== 'header'
    && !(request.source.story === 'footer' && headerTextOverDrawings !== 'every') ? {}
    : headerTextOverDrawings !== 'none' ? { headerWrapBand: headerTextOverDrawings }
    : band ? { headerWrapBand: band.yPt } : {};
  const headerFloats = candidate.floats;
  if (typeof headerWrap.headerWrapBand === 'string') {
    candidate.floats = headerFloats.filter(({ mode, kind }) => (
      kind !== 'shape' && (headerWrap.headerWrapBand === 'every' || mode !== 'topAndBottom')));
  } else if (headerWrap.headerWrapBand !== undefined) {
    const shiftPt = headerWrap.headerWrapBand;
    candidate.floats = headerFloats.map((float) => ({
      ...float, imageY: float.imageY - shiftPt, yTop: float.yTop - shiftPt, yBottom: float.yBottom - shiftPt,
      ...(float.wrapPolygon
        ? { wrapPolygon: float.wrapPolygon.map(({ xPt, yPt }) => ({ xPt, yPt: yPt - shiftPt })) } : {}),
    }));
  }
  // Drawings avoid each other where they stand on the page.
  const headerFloatCount = candidate.floats.length;
  const { settledDrawings = [] } = request;
  candidate.floats = [...candidate.floats, ...settledDrawings];
  const settledFrames = settledDrawings.length === 0 ? {} : {
    frozenAnchorFrames: new Map(settledDrawings.map((float) => [float.anchorOccurrenceId!, Object.freeze({
      xPt: float.imageX, yPt: float.imageY, widthPt: float.imageW, heightPt: float.imageH,
    })])),
  };
  const textBoxHostFrames = request.container.kind !== 'textbox'
    ? undefined
    : request.pageFrames ? storyAnchorPageFrames(request.pageFrames) : null;
  // Its table cells' paragraphs reach those frames through their cell's
  // position in the story (textBoxStoryHostOptions).
  if (textBoxHostFrames !== undefined) candidate.textBoxStoryHostFrames = textBoxHostFrames;
  // Those bands in this story's page frame: the section's physical page and
  // margin box carried into it by the section's own physical-to-logical
  // transform — the inverse of the transform that paints the story's layer
  // (a vertical section's note), the identity for a horizontal or upright
  // physical story. Margin facts are the ones this story's state holds. A
  // section flow fact selects its own (counter-clockwise) frame through
  // sectionWritingMode and the same native physical geometry its anchors use
  // (physicalAnchorFrameOf); the text-direction token alone never decides it.
  const storyPageFrames = request.pageFrames ?? ((): StoryPageFrames => {
    const writingMode = sectionWritingMode(request.section);
    const held = {
      ...request.section.geometry,
      marginLeft: candidate.marginLeft,
      marginRight: candidate.marginRight,
      marginTop: candidate.marginTop,
      marginBottom: candidate.marginBottom,
    };
    const physical = physicalSectionGeometry(held, writingMode);
    const toStory = physicalToLogicalMatrix(
      writingMode,
      { widthPt: physical.pageWidth, heightPt: physical.pageHeight },
    );
    return Object.freeze({
      page: transformRect(toStory, { xPt: 0, yPt: 0, widthPt: physical.pageWidth, heightPt: physical.pageHeight }),
      margin: transformRect(toStory, {
        xPt: physical.marginLeft,
        yPt: physical.marginTop,
        widthPt: Math.max(0, physical.pageWidth - physical.marginLeft - physical.marginRight),
        heightPt: Math.max(0, physical.pageHeight - physical.marginTop - physical.marginBottom),
      }),
    });
  })();
  const storyTableAcquisitions = new Map<string, RetainedTableAcquisition>();
  const placedStoryTables = new Map<string, PlacedStoryTable>(settledTables ?? []);
  settledTables?.forEach(({ registered }) => candidate.floats.push(registered));
  candidate.floatParaSeq += settledTables?.size ?? 0;
  // Where the story text does not wrap, the tables still avoid each other.
  const tableFloatState = state.layoutSettings.compat.headerFooterTextWrapsTables
    ? candidate : { ...candidate, floats: [] };
  let storyTablesBottomPt = settledTables
    ? Math.max(...[...settledTables.values()].map(({ registered }) => registered.imageY + registered.imageH))
    : Number.NEGATIVE_INFINITY;
  let bandDependent = false;
  let pagePlacedFrames = false;
  let pagePlacedDrawings = false;
  const blockInputs: StoryBlockInput[] = root.flatMap((element, index): StoryBlockInput[] => {
    if (request.sourceStart && index < request.sourceStart.blockIndex) return [];
    const source: SourceRef = {
      story: request.source.story,
      storyInstance: request.source.storyInstance,
      path: [index],
    };
    if (element.type === 'unsupportedTextBoxBlock') {
      return [
        {
          type: 'unsupportedTextBoxBlock',
          qName: element.qName,
          sourcePath: element.sourcePath,
        },
      ];
    }
    if (element.type === 'paragraph') return [{ kind: 'paragraph', source }];
    if (element.type !== 'table') {
      throw new Error(`Unsupported ${request.source.story} story block: ${element.type}`);
    }
    const dependencies = candidate.retainedTableAcquisition;
    const table: LayoutTableBlock = element;
    const decision = singleTableDecision(table, request.container.bounds.widthPt, candidate);
    const columns = resolveColumnWidths(table, request.container.bounds.widthPt, candidate, decision);
    const acquisition = acquireRetainedTable(
      table,
      columns,
      request.container.bounds.widthPt,
      candidate,
      source,
      dependencies,
      decision.logical,
      // Rows elect carriers only where the owner context promotes them
      // (header/footer roots; tableRowsElectCarriers).
      { kind: 'story-root', story: request.source.story },
    );
    const input = acquisition.input;
    if (ownerCarrierAnchorsToPage(input) || hasPagePlacedTableContent(acquisition)) {
      bandDependent = true;
    }
    // Owner runs (table-owner-runs.ts) of a header/footer root table become
    // one story block per segment, in source row order; host segments are
    // placed by layoutTable below.
    const segments = tableOwnerSegments(input);
    if (!segments) {
      storyTableAcquisitions.set(input.id, acquisition);
      return [input];
    }
    return segments.map((segment) => {
      const projected = ownerSegmentInput(input, segment);
      shareRotatedCellReacquisition(input, projected);
      storyTableAcquisitions.set(projected.id, Object.freeze({ ...acquisition, input: projected }));
      return projected;
    });
  });
  let previousParagraph: LayoutParagraphBlock | null = null;
  // ECMA-376 §17.3.1.11 frames are story-local: adjacent paragraphs with
  // identical framePr form one frame anchored to the next non-frame
  // paragraph of the same story. Every story paragraph above gets a block.
  const storyFrameGroups = collectBodyFrameGroups(root, () => true);
  const storyFrameAcquisitions = new Map<
    BodyFrameGroup<LayoutParagraphBlock>,
    Readonly<{
      box: FrameBox;
      members: ReadonlyMap<
        ParagraphLayoutSource,
        ReturnType<typeof acquireRetainedFrameGroup>['members'][number]
      >;
    }>
  >();
  const algorithms: BlockLayoutAlgorithms = {
    layoutParagraph(block, placement) {
      const paragraph = bodyStoryElement(source, block.source);
      if (paragraph.type !== 'paragraph') throw new Error('Story paragraph source kind mismatch');
      const sourceIndex = block.source.path[0]!;
      const frameGroup = paragraph.framePr
        ? (storyFrameGroups.get(paragraph) as BodyFrameGroup<LayoutParagraphBlock> | undefined)
        : undefined;
      // Page stories are laid out at the top of a page-sized container and
      // then translated into their header/footer band. A frame whose vertical
      // anchor moves with the story text (vAnchor="text") is placed at the
      // story cursor. A header or footer frame anchored to the page or margin
      // (§17.3.1.11, ST_VAnchor: the page edge or text margins of the page
      // the story is on) is placed on the page: its box is stated through
      // the inverse of the band, so the band translation paints it at its
      // page position and following story paragraphs wrap where it is
      // painted. The frame itself adds no story advance (text its exclusion
      // pushes down still does) and forms no story flow extent
      // (pagePlacedStoryFrame). It makes the story band dependent, so the
      // accepted layout is the one laid out with its own band
      // (body-paginator.ts layoutBandStory). A band-dependent header's band
      // anchors its flow origin, so it does not depend on what the frame
      // pushes. A footer takes its band from its layout without these frames'
      // wrap exclusions (WORD_FOOTER_PAGE_FRAME_FIXED_BAND,
      // `pagePlacedFrameWrap: false`); the wraps then apply inside that band.
      // Drop caps and frames of other stories keep the in-flow fallback.
      const pagePlacedFrame = frameGroup !== undefined
        && (request.source.story === 'header' || request.source.story === 'footer')
        && (frameGroup.framePr.vAnchor === 'page' || frameGroup.framePr.vAnchor === 'margin');
      if (
        frameGroup &&
        (frameGroup.framePr.vAnchor === 'text' || pagePlacedFrame) &&
        frameGroup.framePr.dropCap === 'none'
      ) {
        if (pagePlacedFrame) {
          pagePlacedFrames = true;
          // Laid out without its wrap exclusion, the frame cannot move the
          // footer's flow, so it does not make the band depend on itself.
          if (request.pagePlacedFrameWrap !== false) bandDependent = true;
        }
        // Acquire each group once, at its owner (the first member, whose
        // cursor all members share because frames add no story advance),
        // and reuse it for the remaining members: re-acquiring per member
        // would re-fingerprint the whole group each time.
        let acquisition = storyFrameAcquisitions.get(frameGroup);
        if (!acquisition) {
          candidate.y = placement.cursor.yPt;
          candidate.contentX = placement.container.bounds.xPt;
          candidate.contentW = placement.container.bounds.widthPt;
          let acquiredGroup: ReturnType<typeof acquireRetainedFrameGroup> | undefined;
          const box = resolveFrameBox(
            frameGroup.owner,
            frameGroup,
            candidate,
            frameAnchorLineHeightPx(root, frameGroup.owner, candidate),
            {
              onAcquired: (acquired) => {
                acquiredGroup = acquired;
              },
              story: { story: block.source.story, storyInstance: block.source.storyInstance },
              borderEdgesFor: (member) => storyFrameBorderEdges(
                frameGroup, member, paragraphGapFoldOf(state.layoutSettings.compat)),
              ...(pagePlacedFrame && band ? { storyBandYPt: band.yPt } : {}),
              ...(pagePlacedFrame && request.source.story === 'footer'
                ? { pageOverflowClamp: true as const } : {}),
            },
          );
          if (!acquiredGroup) throw new Error('Story frame acquisition omitted its retained group');
          acquisition = {
            box,
            members: new Map(acquiredGroup.members.map((entry) => [entry.paragraph, entry])),
          };
          storyFrameAcquisitions.set(frameGroup, acquisition);
          // WORD_FOOTER_PAGE_FRAME_FIXED_BAND: a footer's page-placed frame
          // registers no exclusion while its band is found, and a wrap="none"
          // one registers none at all.
          const footerPageFrame = pagePlacedFrame && request.source.story === 'footer';
          if (!footerPageFrame
            || (request.pagePlacedFrameWrap !== false && frameGroup.framePr.wrap !== 'none')) {
            registerFrameFloat(box, frameGroup.framePr, candidate);
          }
        }
        const member = acquisition.members.get(paragraph);
        if (!member) throw new Error('Story frame acquisition omitted its retained member');
        // The frame occupies no ordinary story flow; the anchor paragraph
        // that follows starts at the same cursor and wraps around it.
        // Story flow owns every retained root it returns (layoutFlowBlocks
        // invariant); the positioned geometry itself is unchanged.
        return {
          layout: Object.freeze({
            ...member.fragment,
            flowDomainId: placement.container.id,
            ...(pagePlacedFrame ? { pagePlacedStoryFrame: true as const } : {}),
          }),
          nextCursor: placement.cursor,
        };
      }
      const continuation = request.sourceStart?.blockIndex === sourceIndex
        ? request.sourceStart.paragraph : undefined;
      const continuing = continuation?.boundary != null;
      const previousCandidate = sourceIndex > 0 ? root[sourceIndex - 1] : undefined;
      const previous: LayoutParagraphBlock | null =
        previousCandidate?.type === 'paragraph' ? previousCandidate : null;
      const nextCandidate = root[sourceIndex + 1];
      const next: LayoutParagraphBlock | null =
        nextCandidate?.type === 'paragraph' ? nextCandidate : null;
      const previousAfterPt = previousParagraph?.spaceAfter ?? 0;
      const spacing = paragraphGapAdjustment(
        previousParagraph,
        paragraph,
        previousAfterPt,
        paragraph.spaceBefore,
        paragraphGapFoldOf(state.layoutSettings.compat),
      );
      const startYPt = Math.max(
        placement.container.bounds.yPt,
        placement.cursor.yPt - spacing.overlap,
      );
      candidate.y = startYPt;
      candidate.contentX = placement.container.bounds.xPt;
      candidate.contentW = placement.container.bounds.widthPt;
      const publicRuns = paragraph.runs.filter(
        (run, runIndex) => publicAnchorBridge(block.source, runIndex) !== null,
      );
      if (publicRuns.length > 0) {
        registerAnchorFloats(
          Object.freeze({ ...paragraph, runs: Object.freeze(publicRuns) }),
          candidate,
          candidate.y,
        );
      }
      const context = resolveStateParagraphLayoutContext(candidate, paragraph);
      // A detached story (header, footer, note, text box) keeps the
      // §17.3.1.24 group: Word's changed-box split is main-body policy.
      const borderEdges = resolveParagraphBorderEdges(
        previous, paragraph, next, false, paragraphBoxSplit(state.layoutSettings.compat, false),
        paragraphGapFoldOf(state.layoutSettings.compat),
      );
      const topBorder = paragraphContextWithTopBorder(
        context,
        paragraph,
        borderEdges.top,
        spacing.suppressBefore || continuing,
        continuing,
      );
      const result = acquireRegisteredParagraph(candidate, paragraph, {
        id: `${block.source.story}:${block.source.storyInstance}:${block.source.path.join('.')}`,
        source: block.source,
        flowDomainId: placement.container.id,
        ordinaryFlow: true,
        context: topBorder.context,
        placement: {
          startYPt,
          paragraphXPt: placement.container.bounds.xPt,
          availableWidthPt: placement.container.bounds.widthPt,
          ...(placement.container.noWrap ? { noWrap: true } : {}),
          ...(placement.container.noWrap && placement.container.noWrapMaximumWidthPt !== undefined
            ? { noWrapMaximumWidthPt: placement.container.noWrapMaximumWidthPt } : {}),
          maximumYPt: placement.availableBounds.yPt + placement.availableBounds.heightPt,
          clearStopYPt: placement.availableBounds.yPt + placement.availableBounds.heightPt,
          suppressSpaceBefore: topBorder.suppressSpaceBefore,
        },
        measurer: {
          context: candidate.ctx,
          fontFamilyClasses: candidate.fontFamilyClasses,
        },
        environment: paragraphMeasurementEnvironment(candidate),
        exclusions: paragraphWrapExclusions(request.uprightExclusions?.length
          ? [...candidate.floats, ...storyUprightExclusionFloats(
              request.uprightExclusions, context, startYPt,
              placement.container.bounds.xPt, placement.container.bounds.xPt + placement.container.bounds.widthPt,
            )]
          : candidate.floats, placement.container.id),
        anchorCollisions: paragraphAnchorCollisions([...headerFloats, ...candidate.floats.slice(headerFloatCount)]),
        containerShading: candidate.containerShading,
        paragraphBorderEdges: borderEdges,
        // WORD_PARAGRAPH_BORDER_FLOW_RESERVATION: space after adds to the border.
        trailingExtentPt: context.spaceAfterPt + (
          borderEdges.bottom === 'none' ? 0 : bottomBorderExtentPt(paragraph.borders)),
        continuesFromPrevious: continuing,
        ...(continuation?.sourceRangeStart === undefined ? {} : { sourceRangeStart: continuation.sourceRangeStart }),
        // A story laid out without a page bottom (a text box or note band)
        // still places its page-positioned shapes against the real page
        // (WORD_STORY_VML_PAGE_POSITION alignment and percentages).
        anchorFrames: bodyAnchorReferenceFrames(candidate),
        ...(candidate.pageH === Number.MAX_SAFE_INTEGER && hasPagePositionedStoryAnchor(paragraph)
          ? { storyAnchorFrames: bodyAnchorReferenceFrames({
              ...candidate, pageH: request.section.geometry.pageHeight,
            }) }
          : {}),
        // Nested text boxes in this story take the story's own section,
        // page and frame, not the body's current location.
        acquireCompleteStory: completeTextBoxStoryAcquirerFor(candidate),
        // A page story's host flow receives its band. A text box story's
        // anchor frames are not its page: its drawings' text box stories
        // reach the page frames its box carried into it, which page-owned
        // axes keep and its flow reaches by the box's shift; without them
        // (no page band reaches the story) they get no page frames.
        ...(request.bandTranslationPt ? { hostFlowPageTranslationPt: request.bandTranslationPt } : {}),
        ...headerWrap,
        ...settledFrames,
        ...textBoxStoryHostOptions(candidate, { xPt: 0, yPt: 0 }),
      }, undefined, continuing ? { boundary: continuation!.boundary! } : undefined);
      // From its own paragraph on, the paragraph's exclusion stands for it.
      if (settledDrawings.length > 0) {
        const owned = new Set(result.layout.drawings.map(({ anchorLayer }) => anchorLayer?.occurrenceId));
        candidate.floats = candidate.floats.filter(({ anchorOccurrenceId }) => !anchorOccurrenceId || !owned.has(anchorOccurrenceId));
      }
      // WORD_HEADER_ANCHOR_WRAP: such a drawing wraps the story where the band
      // places it. As beside a page-placed frame, the band of a header does
      // not depend on what it pushes down; a footer finds its band in layoutBandStory.
      if ((request.source.story === 'header' || request.source.story === 'footer') && headerTextOverDrawings === 'none'
        && result.layout.anchorFrames?.some((frame) => frame.status === 'resolved' && frame.geometry.wrapBounds !== null
          && frame.geometry.wrap.kind !== 'none' && anchorAxisOwnership(frame, 'vertical') === 'page')) {
        bandDependent = true;
        pagePlacedDrawings = true;
      }
      const retained = request.source.story === 'footnote' || request.source.story === 'endnote'
        ? deepFreezePlainDataWithFrozenAliases({
            ...result.layout,
            noteLineEndBoundaries: result.measured.markOnly ? Object.freeze([]) : paragraphSourceBoundaries(result.measured),
            ...(continuation ? { noteSourceStart: continuation } : {}),
            ...(request.source.story === 'footnote' && paragraph.widowControl === false
              ? { noteWidowControlOff: true as const } : {}),
          }, result.layout)
        : result.layout;
      previousParagraph = paragraph;
      const nextCursor = {
        xPt: placement.cursor.xPt,
        yPt: startYPt + retained.advancePt,
      };
      candidate.y = nextCursor.yPt;
      // Trailing space-after is allocation, not occupied flow (as in body
      // placement). A contextualSpacing fold starts the next paragraph inside
      // the previous space-after, which would otherwise report a false
      // FLOW_OVERLAP. The origin stays at the allocation start so story
      // positioning and anchor extents keep their leading-spacing arithmetic.
      const contentOwned = retained.ordinaryFlow
        ? deepFreezePlainDataWithFrozenAliases({
            ...retained,
            flowBounds: Object.freeze({
              ...retained.flowBounds,
              heightPt: Math.max(
                0,
                retained.flowBounds.heightPt - retained.spacing.afterPt,
              ),
            }),
          }, retained)
        : retained;
      return { layout: contentOwned, nextCursor };
    },
    layoutTable(block, placement) {
      const normalizedInput: TableLayoutInput = {
        ...block,
        flowDomainId: placement.container.id,
      };
      if (block.ownerHost) {
        return layoutStoryOwnerHost(normalizedInput, block.ownerHost.framePr, placement);
      }
      const position = storyTablePosition(block);
      if (position) {
        const placed = placedStoryTables.get(block.id)
          ?? placeStoryTable(normalizedInput, position, placement.cursor.yPt);
        return { layout: placed.layout, nextCursor: placement.cursor };
      }
      previousParagraph = null;
      const result = normalizedInput.ordinaryFlow
        ? layoutStoryFlowTable(normalizedInput, placement)
        : layoutStoryTable(normalizedInput, placement, band);
      candidate.y = result.nextCursor.yPt;
      return result;
    },
  };
  /**
   * An ordinary-flow story table, admitted below the story's preceding text
   * exclusions it may not sit beside by the body's resolver
   * (resolveBlockFlowAdmission). The exclusions are the story's registered
   * floats, in story coordinates as its paragraphs consume them (a story-root
   * host's page-owned axes are registered through the inverse of the band), so
   * the table is admitted in its own coordinate space. The cleared start moves
   * the cursor and the available bounds' top, keeping their x, width and
   * bottom, and the next cursor follows the table laid out there. A table is
   * laid out again at each move, since its extent may depend on where its
   * page-placed content lands; the start is monotone and each move clears at
   * least one exclusion for good, so there are at most `blockers.length`
   * moves. Host segments never come here (layoutStoryOwnerHost): a host
   * avoids neither earlier hosts nor its own exclusion.
   */
  function layoutStoryFlowTable(
    input: TableLayoutInput,
    placement: FlowBlockPlacement,
  ): BlockLayoutResult<TableLayout> {
    const blockers = candidate.floats.map(floatRectParticipant);
    const bottomPt = placement.availableBounds.yPt + placement.availableBounds.heightPt;
    let at = placement;
    for (let moveCount = 0; ; moveCount += 1) {
      const result = layoutStoryTable(input, at, band);
      if (blockers.length === 0) return result;
      const { flowBounds } = result.layout;
      const admittedYPt = resolveBlockFlowAdmission({
        inlineStartPt: flowBounds.xPt,
        inlineEndPt: flowBounds.xPt + flowBounds.widthPt,
        flowBandStartPt: at.availableBounds.xPt,
        flowBandEndPt: at.availableBounds.xPt + at.availableBounds.widthPt,
        blockStartPt: at.cursor.yPt,
        blockExtentPt: result.layout.advancePt,
        blockers,
        overlapEpsilonPt: FLOAT_OVERLAP_EPS,
      }).blockStartPt;
      if (admittedYPt <= at.cursor.yPt) return result;
      if (moveCount === blockers.length) {
        throw new LayoutInvariantError('NON_CONVERGENCE', `story table ${input.id} admission did not converge`);
      }
      at = {
        container: at.container,
        cursor: { xPt: at.cursor.xPt, yPt: admittedYPt },
        availableBounds: {
          ...at.availableBounds,
          yPt: admittedYPt,
          heightPt: Math.max(0, bottomPt - admittedYPt),
        },
      };
    }
  }
  /**
   * A story table at `placement`. With `toPage` (story → page translation of
   * the placement's coordinates) the page-placed content below its cells is
   * placed through it, as a paginated table places it through its page
   * translation.
   */
  function layoutStoryTable(
    input: TableLayoutInput,
    placement: FlowBlockPlacement,
    toPage: Readonly<{ xPt: number; yPt: number }> | undefined,
  ): BlockLayoutResult<TableLayout> {
    const acquisition = storyTableAcquisitions.get(input.id);
    if (!acquisition) return layoutRetainedTableInput(input, placement, storyServices);
    if (!toPage || !hasPagePlacedTableContent(acquisition)) {
      // An owner segment is a slice of the table: its rotated cells' lines
      // follow the segment's own rules.
      return layoutTableFragment(acquisition, input, placement, storyServices);
    }
    // Laid out whole at its page position, as a nested table placed by its
    // parent's pagination is: §17.4.57 positioned tables at any depth given
    // final frames on the page (a story table resolves no other way; before
    // this they were never placed). Their resolutions avoid only each other:
    // a story keeps no page float registry.
    shareRotatedCellReacquisition(acquisition.input, input);
    const layout = layoutWholeTableOnPage({ ...acquisition, input }, {
      availableHeightPt: placement.availableBounds.heightPt,
      freshPageHeightPt: placement.availableBounds.heightPt,
      placement,
      services: storyServices,
      compatibility: 'word',
      page: {
        physicalPageIndex: request.pageIndex,
        displayPageNumber: candidate.displayPageNumber ?? request.pageIndex + 1,
        occurrenceId: `${request.container.id}:${input.id}`,
      },
      pagePlacement: {
        frames: storyPageFrames,
        translationPt: toPage,
        reacquireParagraph: (blockRequest) => reacquireBodyTableBlock(candidate, source, blockRequest),
      },
      floatingTableFrames: {
        page: storyPageFrames.page,
        margin: storyPageFrames.margin,
        column: storyPageFrames.margin,
      },
      floatingTableRegistry: Object.freeze({
        coordinateSpace: 'logical-page-points' as const,
        flowDomainId: request.container.id,
        entries: Object.freeze([]),
        nextParagraphId: 0,
      }),
      reacquirePageDependentBlock: (blockRequest) => reacquireBodyTableBlock(candidate, source, blockRequest),
    });
    return {
      layout,
      nextCursor: { xPt: placement.cursor.xPt, yPt: placement.cursor.yPt + layout.advancePt },
    };
  }
  /**
   * A header/footer story-root cell-owner host (library policy,
   * table-owner-runs.ts; only those roots elect, tableRowsElectCarriers).
   * Story-domain owner frame: page and margin bands are the destination
   * page's on both axes; text bands are the story column and the story
   * cursor. A header/footer is laid out before its band translation, so a
   * page/margin result is stated in page coordinates and the layout owns
   * those axes (`ownerHostPageAxes`): like a page-owned anchor layer, the
   * translation leaves them in place and they do not form the story's flow
   * extent. The host advances no story flow and is never split (stories are
   * not paginated). Its exclusion wraps the following story paragraphs, which
   * are laid out in story coordinates: page-owned axes of the exclusion are
   * stated through the inverse of the band, so the wrap lands where the host
   * is painted. A page/margin carrier makes the story band dependent
   * (body-paginator.ts layoutBandStory), so its accepted layout always has
   * its band; an unbanded trial keeps those axes in page coordinates, as
   * page-owned story anchors' exclusions do.
   */
  function layoutStoryOwnerHost(
    input: TableLayoutInput,
    framePr: FramePr,
    placement: FlowBlockPlacement,
  ): BlockLayoutResult<TableLayout> {
    const container = placement.container.bounds;
    const gridWidthPt = input.columnWidthsPt.reduce((sum, width) => sum + width, 0);
    const viewportWidthPt = Math.max(framePr.w ?? gridWidthPt, gridWidthPt);
    const pageAxes = ownerHostPageAxes(framePr);
    // Page translation of the host layout's coordinates: its page-owned axes
    // already are page coordinates.
    const hostToPage = band ? {
      xPt: pageAxes.horizontal ? 0 : band.xPt,
      yPt: pageAxes.vertical ? 0 : band.yPt,
    } : undefined;
    const layoutAt = (xPt: number, yPt: number) => layoutStoryTable(input, {
      container: placement.container,
      cursor: { xPt, yPt },
      availableBounds: { xPt, yPt, widthPt: viewportWidthPt, heightPt: placement.availableBounds.heightPt },
    }, hostToPage).layout;
    // The page, not the (possibly unbounded) story capacity.
    const frameAt = (extentPt: number) => ownerHostPageFrameBox(
      framePr, storyPageFrames, container.xPt, container.widthPt, placement.cursor.yPt, gridWidthPt, extentPt,
    );
    // The frame box depends on the host extent (yAlign, the page clamp) and,
    // through page-placed content below its cells (a positioned child its
    // anchor paragraph wraps around), the extent on where the host is placed.
    // The host is painted, framed and excluded by ONE placement: the exact
    // fixed point of box.y = frameAt(extent of the host laid out at box.y)
    // (library consistency policy, not a Word guarantee). The frame x does not
    // depend on the extent. A host whose extent does not move with it is
    // accepted by its first evaluation, so it is laid out twice, as before.
    // The limit is a resource guard only; no fixed point (a residual that
    // changes sign by a jump) fails closed. The error is restated as a plain
    // invariant so no exact-state recovery around the story can absorb it.
    const startBox = frameAt(layoutAt(container.xPt, placement.cursor.yPt).advancePt);
    let solved: Readonly<{ box: FrameBox; placed: TableLayout }>;
    try {
      solved = solveExactTranslation(startBox.y, (yPt) => {
        const laidOut = layoutAt(startBox.x, yPt);
        const next = frameAt(laidOut.advancePt);
        return { value: { box: next, placed: laidOut }, implied: next.y };
      }, 16);
    } catch (error) {
      if (error instanceof ExactConvergenceError) {
        throw new LayoutInvariantError(
          'NON_CONVERGENCE',
          `story cell-owner host placement did not converge (${error.reason}; ${error.states.length} states)`,
        );
      }
      throw error;
    }
    const { box, placed } = solved;
    // Laid out before its own exclusion is registered with the story.
    const occupied = ownerHostOccupiedBox(box, framePr, placed.advancePt);
    registerFrameFloat(band ? frameBoxAt(
      occupied,
      occupied.x - (pageAxes.horizontal ? band.xPt : 0),
      occupied.y - (pageAxes.vertical ? band.yPt : 0),
    ) : occupied, framePr, candidate);
    const finished = finishOwnerHostLayout(placed, framePr, gridWidthPt, box.x);
    const pageOwned = pageAxes.horizontal || pageAxes.vertical;
    return {
      layout: pageOwned ? Object.freeze({ ...finished, ownerHostPageAxes: pageAxes }) : finished,
      nextCursor: placement.cursor,
    };
  }
  /** The position of a root table of a header or footer
   * (WORD_HEADER_FOOTER_POSITIONED_TABLE); null in every other story. */
  function storyTablePosition(input: TableLayoutInput) {
    if (input.ordinaryFlow || input.ownerHost
      || (request.source.story !== 'header' && request.source.story !== 'footer')) return null;
    const table = bodyStoryElement(source, input.source);
    const positioning = table.type === 'table'
      ? candidate.acquisitionInputs.tableFormatInput(table).positioning : null;
    if (table.type !== 'table' || !positioning) return null;
    // WORD_HEADER_FOOTER_POSITIONED_TABLE (6): jc aligns the box in its
    // anchor frame and wins over tblpX; before mode 15 tblInd adds to tblpX.
    const aligned = table.jc === 'center' ? 'center' : table.jc === 'right' || table.jc === 'end' ? 'right' : null;
    const shifts = positioning.xAlign == null && table.bidiVisual !== true;
    return {
      positioning: shifts && aligned ? { ...positioning, xAlign: aligned }
        : shifts && !state.layoutSettings.compat.headerFooterTextWrapsTables
          ? { ...positioning, xPt: positioning.xPt + (table.tblInd ?? 0) } : positioning,
      overlap: table.overlap === 'never' ? 'never' as const : 'overlap' as const };
  }
  /**
   * WORD_HEADER_FOOTER_POSITIONED_TABLE: a positioned table (§17.4.57) of the
   * header or footer root, in story coordinates. The page and margin frames
   * are the destination page's through the inverse of the band; a layout
   * without its band is only a trial for them. The table advances no flow.
   */
  function placeStoryTable(
    input: TableLayoutInput,
    { positioning, overlap }: NonNullable<ReturnType<typeof storyTablePosition>>,
    cursorYPt: number,
  ): PlacedStoryTable {
    const text = request.container.bounds;
    const widthPt = input.columnWidthsPt.reduce((sum, width) => sum + width, 0);
    const layoutAt = (xPt: number, yPt: number) => layoutStoryTable(input, {
      container: request.container,
      cursor: { xPt, yPt },
      availableBounds: { xPt, yPt, widthPt, heightPt: text.heightPt },
    }, band).layout;
    const toStory = (rect: LayoutRect): LayoutRect => ({
      ...rect, xPt: rect.xPt - (band?.xPt ?? 0), yPt: rect.yPt - (band?.yPt ?? 0),
    });
    const page = toStory(storyPageFrames.page);
    const pageBottomPt = page.yPt + page.heightPt;
    const pagePlaced = positioning.vertAnchor === 'page' || positioning.vertAnchor === 'margin';
    const bandTrial = request.pagePlacedFrameWrap === false;
    const boxFor = (heightPt: number) => {
      const box = resolveFloatingTableBoxPt(positioning, {
        page,
        margin: toStory(storyPageFrames.margin),
        text: { xPt: text.xPt, yPt: cursorYPt, widthPt: text.widthPt, heightPt },
      }, widthPt, heightPt);
      if (pagePlaced || !band || bandTrial || box.y + heightPt <= pageBottomPt) return box;
      return { ...box, y: Math.max(page.yPt, pageBottomPt - heightPt) };
    };
    let layout = layoutAt(text.xPt, cursorYPt);
    let box = boxFor(layout.advancePt);
    const acquisition = storyTableAcquisitions.get(input.id);
    if (acquisition && hasPagePlacedTableContent(acquisition)) {
      // The content of its cells depends on where the table is.
      layout = layoutAt(box.x - (layout.flowBounds.xPt - text.xPt), box.y);
      box = { ...box, h: layout.advancePt };
    } else {
      // tblInd and jc (§17.4.50, §17.4.28) moved the flow layout; §17.4.57
      // places the box itself.
      layout = translateTableLayout(layout, {
        xPt: box.x - layout.flowBounds.xPt, yPt: box.y - layout.flowBounds.yPt,
      });
    }
    const registered = pushFloatRect(tableFloatState, {
      x: box.x, y: box.y, w: box.w, h: box.h,
      dl: positioning.leftFromTextPt,
      dr: positioning.rightFromTextPt,
      dt: positioning.topFromTextPt,
      db: positioning.bottomFromTextPt,
      kind: 'table',
      mode: 'square',
      side: 'bothSides',
      imageKey: '',
      paraId: tableFloatState.floatParaSeq++,
      avoidOverlap: true,
      tableOverlap: overlap,
    });
    // tblOverlap="never" (§17.4.56) can move it off another positioned table.
    if (registered.imageX !== box.x || registered.imageY !== box.y) {
      layout = translateTableLayout(layout, { xPt: registered.imageX - box.x, yPt: registered.imageY - box.y });
    }
    if (pagePlaced) {
      pagePlacedFrames = true;
      // As a page-placed frame, it does not take part in finding the band.
      if (bandTrial) tableFloatState.floats.splice(tableFloatState.floats.indexOf(registered), 1);
      else bandDependent = true;
    } else {
      storyTablesBottomPt = Math.max(storyTablesBottomPt, registered.imageY + registered.imageH);
    }
    const placed = Object.freeze({
      registered,
      pagePlaced,
      layout: Object.freeze({
        ...layout,
        ordinaryFlow: false,
        storyPositioned: Object.freeze({
          exclusionBounds: Object.freeze({
            xPt: registered.xLeft,
            yPt: registered.yTop,
            widthPt: registered.xRight - registered.xLeft,
            heightPt: registered.yBottom - registered.yTop,
          }),
          overlap,
        }),
      }),
    });
    placedStoryTables.set(input.id, placed);
    return placed;
  }
  // The text before a page- or margin-anchored table keeps clear of it too.
  for (const input of blockInputs) {
    if (!('columnWidthsPt' in input)) continue;
    const position = storyTablePosition(input);
    if (position?.positioning.vertAnchor === 'page' || position?.positioning.vertAnchor === 'margin') {
      placeStoryTable({ ...input, flowDomainId: request.container.id }, position, request.container.bounds.yPt);
    }
  }
  attachStoryBlockLayoutAlgorithms(storyServices, algorithms);
  const acquired = layoutSharedStory(
    {
      source: request.source,
      container: request.container,
      blocks: Object.freeze(blockInputs),
    },
    storyServices,
  );
  if (storyTablesBottomPt !== Number.NEGATIVE_INFINITY) {
    // A text-anchored table past the page's bottom edge is moved up to it, so
    // its place depends on the band after all.
    const { pageHeight, headerDistance, footerDistance } = request.section.geometry;
    const belowOriginPt = storyTablesBottomPt - request.container.bounds.yPt;
    if (!band && belowOriginPt > (request.source.story === 'header'
      ? pageHeight - headerDistance : acquired.advancePt + footerDistance)) {
      pagePlacedFrames = true;
      if (request.pagePlacedFrameWrap !== false) bandDependent = true;
    }
    // Text laid out before a text-anchored table that covers it is laid out
    // again around the table, which keeps its place.
    if (tableFloatState === candidate && !settledTables) {
      const covers = [...placedStoryTables].some(([id, { layout, pagePlaced }]) => {
        const at = pagePlaced ? 0 : acquired.blocks.findIndex((block) => block.id === id);
        return acquired.blocks.slice(0, at).some((block) => block.kind === 'paragraph' && block.ordinaryFlow
          && block.flowBounds.yPt < layout.flowBounds.yPt + layout.flowBounds.heightPt - FLOAT_OVERLAP_EPS
          && layout.flowBounds.yPt < block.flowBounds.yPt + block.flowBounds.heightPt - FLOAT_OVERLAP_EPS);
      });
      if (covers) {
        return layoutBodyStory(dependencies, request, root, separatorRoot,
          new Map([...placedStoryTables].filter(([, { pagePlaced }]) => !pagePlaced)));
      }
    }
  }
  // A text box of a story paragraph places its own story's page-placed
  // content through the band that paragraph receives
  // (hostFlowPageTranslationPt above).
  const textBoxBandDependent = acquired.blocks.some((block) => block.kind === 'paragraph'
    && block.textBoxes.some((textBox) => textBox.story.bandDependent === true));
  const acrossPages = request.container.id === SHARED_PAGE_STORY_DOMAIN;
  const retained = deepFreezePlainData({
    ...acquired,
    ...(bandDependent || textBoxBandDependent ? { bandDependent: true as const } : {}),
    ...(pagePlacedFrames ? { pagePlacedFrames: true as const } : {}),
    ...(pagePlacedDrawings ? { pagePlacedDrawings: true as const } : {}),
    ...(acrossPages ? { sharedSource: request.source } : {}),
    blocks: Object.freeze(
      acquired.blocks.map((block, index) => {
        if (block.kind !== 'paragraph' && block.kind !== 'table') {
          throw new Error(`Shared story emitted unsupported node: ${block.kind}`);
        }
        // Its pages project the blocks (pageStoryOccurrence).
        if (acrossPages) return block;
        return projectBodyOccurrence(block, {
          occurrenceId: `${request.container.id}:block:${index}`,
          destination: {
            coordinateSpace: 'logical-page-points',
            flowDomainId: request.container.id,
            translation: { xPt: 0, yPt: 0 },
          },
        });
      }),
    ),
  });
  if ((request.source.story === 'footnote' || request.source.story === 'endnote')
    && noteOverflowAllowed(services, request.source.story, [request.source.storyInstance])) {
    const kind = request.source.story;
    const noteId = request.source.storyInstance;
    const policy = noteOverflowPolicyOf(services);
    const sourceUnits = footnoteAcquisitionWorkBudgetOf(services)!.sourceUnits(root);
    // Recovery's retained-table predicates/indexes visit source independently
    // of acquisition misses. Debit their actual work against the same note's
    // 32*(source units+1) allowance; retries preserve the original v0.89 error.
    const chargeSourceScan = (units: number) => policy?.charge(kind, noteId, sourceUnits, units);
    retained.blocks.forEach((block, index) => {
      const original = acquired.blocks[index];
      const acquisition = original && storyTableAcquisitions.get(original.id);
      if (block.kind === 'table' && acquisition) registerFootnoteTable(block, acquisition, storyServices, {
        physicalPageIndex: request.pageIndex,
        displayPageNumber: candidate.displayPageNumber ?? request.pageIndex + 1,
        occurrenceId: block.id,
      }, chargeSourceScan);
    });
  }
  return retained;
}

function applyBodyAcquisitionLocationTo(
  services: LayoutServices,
  target: BodyAcquisitionState,
  next: BodyAcquisitionLocation,
): void {
  const geometry = next.section.geometry;
  target.sectionLayout = next.section as SectionLayoutContext;
  // Each retained occurrence owns its physical anchor frame; a horizontal
  // section clears it. Two native sections can share the nominal `btLr`
  // token and still differ in frame.
  target.verticalPhys = physicalAnchorFrameOf(next.section);
  target.pageIndex = next.pageIndex;
  const page = fieldAcquisitionContextOf(services).resolveDestinationPage?.(next.pageIndex);
  target.displayPageNumber = page?.displayPageNumber ?? next.pageIndex + 1;
  target.pageNumberFormat = page?.pageNumberFormat ?? target.pageNumberFormat;
  target.pageWidth = geometry.pageWidth;
  target.pageH = geometry.pageHeight;
  target.marginLeft = geometry.marginLeft;
  target.marginRight = geometry.marginRight;
  target.marginTop = bodyMarginInsetPt(geometry.marginTop);
  target.marginBottom = bodyMarginInsetPt(geometry.marginBottom);
  target.contentX = next.availableBounds.xPt;
  target.contentW = next.availableBounds.widthPt;
  target.y = next.cursorPt.yPt;
}

function setBodyAcquisitionLocation(
  services: LayoutServices,
  state: BodyAcquisitionState,
  sessionState: BodySessionDependencies['sessionState'],
  next: BodyAcquisitionLocation,
): void {
  sessionState.location = next;
  applyBodyAcquisitionLocationTo(services, state, next);
}

interface BodySessionDependencies {
  readonly source: LayoutSourceStore;
  readonly dependencies: ConcreteBodyKernelContext;
  readonly services: LayoutServices;
  readonly state: BodyAcquisitionState;
  readonly sessionState: {
    location: BodyAcquisitionLocation;
    floatRegistry: FloatRegistrySnapshotPt;
    drawingCollisionRegistry: DrawingMLCollisionRegistrySnapshotPt;
  };
  readonly footnotesById: ReturnType<typeof indexNotes>;
  readonly endnotesById: ReturnType<typeof indexNotes>;
  readonly storyAcquisitionContext: BodyStoryAcquisitionContext;
  readonly pageRegistryFlowDomainId: (pageIndex: number) => string;
  readonly measureContext: MeasurementTextContext;
  readonly publicAnchorBridge: typeof publicAnchorBridge;
  readonly effectiveTablePositioning: typeof effectiveTablePositioning;
}

/** Fold wrapped fragments of one physical line into its single source cut. */
function paragraphSourceBoundaries(measured: ReturnType<typeof acquireParagraphResult>['measured']) {
  return Object.freeze(measured.lines.flatMap((line, index) => {
    if (line.layout.physicalLineIndex !== undefined
      && measured.lines[index + 1]?.layout.physicalLineIndex === line.layout.physicalLineIndex) return [];
    const boundary = line.layout.consumedEnd;
    if (!boundary) throw new Error('Measured line omitted its source boundary');
    return [boundary];
  }));
}

// Each member of a retained frame group is looked up directly rather than by
// scanning the group's members (O(n^2) for a group of n members).
const retainedFrameMembers = new WeakMap<
  ReturnType<typeof acquireRetainedFrameGroup>,
  ReadonlyMap<unknown, ReturnType<typeof acquireRetainedFrameGroup>['members'][number]>
>();

function retainedFrameMember(
  acquired: ReturnType<typeof acquireRetainedFrameGroup>,
  paragraph: unknown,
): ReturnType<typeof acquireRetainedFrameGroup>['members'][number] | undefined {
  let members = retainedFrameMembers.get(acquired);
  if (!members) {
    const byParagraph = new Map<unknown, ReturnType<typeof acquireRetainedFrameGroup>['members'][number]>();
    // The first entry wins, as `Array.prototype.find` did.
    for (const member of acquired.members) {
      if (!byParagraph.has(member.paragraph)) byParagraph.set(member.paragraph, member);
    }
    members = byParagraph;
    retainedFrameMembers.set(acquired, members);
  }
  return members.get(paragraph);
}

function measureBodyParagraphEntry(
  context: BodySessionDependencies,
  request: Parameters<NonNullable<BodyLayoutSession['measureParagraph']>>[0],
): ReturnType<NonNullable<BodyLayoutSession['measureParagraph']>> {
  const {
    source,
    dependencies,
    services,
    state,
    sessionState,
    publicAnchorBridge,
  } = context;
  setBodyAcquisitionLocation(services, state, sessionState, request.location);
  const paragraph = sourceElement(dependencies.source, request.input.source);
  if (paragraph.type !== 'paragraph') throw new Error('Paragraph source kind mismatch');
  if (paragraph.framePr) {
    if (request.continuation.boundary !== null) {
      throw new Error('Body frame acquisition cannot continue across flow regions');
    }
    let acquiredGroup: ReturnType<typeof acquireRetainedFrameGroup> | undefined;
    const frameGroup = bodyFrameGroupFor(paragraph);
    if (!frameGroup) {
      throw new Error('Body frame acquisition requires an indexed adjacency group');
    }
    const frameKey = `frame:${frameGroup.id}`;
    // WORD_TEXT_FRAME_PRECEDING_TEXT_PUSH applies to text-anchored frames;
    // drop caps sit in their anchor paragraph instead.
    const pushesPrecedingText = request.input.textFrameMember === true;
    const frozen = pushesPrecedingText ? state.frozenAnchorFrames?.get(frameKey) : undefined;
    const box = resolveFrameBox(
      paragraph,
      frameGroup,
      state,
      frameAnchorLineHeightPx(source.blocks.body, paragraph, state),
      {
        onAcquired: (acquired) => {
          acquiredGroup = acquired;
        },
        ...(frozen ? { frozenYPt: frozen.yPt } : {}),
        ...(request.location.anchorMargins ? { pageOpeningMargins: request.location.anchorMargins } : {}),
      },
    );
    if (!acquiredGroup) throw new Error('Body frame acquisition omitted its retained group');
    const member = retainedFrameMember(acquiredGroup, paragraph);
    if (!member) throw new Error('Body frame acquisition omitted its retained member');
    const absoluteVertical =
      paragraph.framePr.vAnchor === 'page' || paragraph.framePr.vAnchor === 'margin';
    const frameOccurrenceId = box.exclusionId ?? `frame:${request.input.source.path.join(':')}`;
    const frameEntry: Extract<FloatRegistryEntryPt, { kind: 'frame' }> = Object.freeze({
      kind: 'frame',
      occurrenceId: frameOccurrenceId,
      exclusionId: frameOccurrenceId,
      paragraphId: sessionState.floatRegistry.nextParagraphId,
      exclusionMode: frameWrapExclusionMode(frameGroup.framePr),
      ...(frameGroup.framePr.wrap === 'none' ? {} : { avoidedByTablesAfter: request.input.source.path[0]! }),
      ...(frameGroup.framePr.dropCap === 'drop' || frameGroup.framePr.dropCap === 'margin'
        // The text stands on its right only (registerFrameFloat).
        ? { dropCap: true as const, wrapSide: 'right' } : {}),
      bounds: Object.freeze({
        xPt: box.x,
        yPt: box.y,
        widthPt: box.w,
        heightPt: box.h,
      }),
      exclusionBounds: Object.freeze({
        xPt: box.exLeft,
        yPt: box.exTop,
        widthPt: box.exRight - box.exLeft,
        heightPt: box.exBottom - box.exTop,
      }),
    });
    return Object.freeze({
      layout: member.fragment,
      blockExtentPt: 0,
      fragmentation: Object.freeze({ kind: 'indivisible' as const }),
      placement: Object.freeze({
        coordinateSpace: 'logical-body' as const,
        xPt: member.fragment.flowBounds.xPt,
        yPt: member.fragment.flowBounds.yPt,
        sectionFlowOwnership: absoluteVertical ? ('page' as const) : ('host-flow' as const),
      }),
      ...(paragraph === frameGroup.owner
        ? {
            // §17.3.1.11 makes identical adjacent framePr paragraphs one frame,
            // so page admission belongs to the owner before any member is painted.
            retainedFootnoteReferenceIds: Object.freeze([
              ...new Set(
                acquiredGroup.members.flatMap((candidate) =>
                  footnoteIdsInRetainedSlice(candidate.fragment),
                ),
              ),
            ]),
          }
        : {}),
      ...(!absoluteVertical && paragraph === frameGroup.owner
        ? {
            relocationBlockExtentPt: Math.max(0, box.y + box.h - request.location.cursorPt.yPt),
          }
        : {}),
      ...(paragraph === frameGroup.owner && pushesPrecedingText
        ? {
            frameCarry: Object.freeze({
              key: frameKey,
              runKey: `frame-run:${frameRunStartIndex(source.blocks.body, frameGroup.sourceIndices[0]!)}`,
              paragraphSource: request.input.source,
              frozen: frozen !== undefined,
              bounds: frameEntry.bounds,
              exclusionBounds: frameEntry.exclusionBounds,
              exclusionMode: frameWrapExclusionMode(frameGroup.framePr),
              ...(frameEntry.avoidedByTablesAfter === undefined
                ? {} : { avoidedByTablesAfter: frameEntry.avoidedByTablesAfter }),
            }),
          }
        : {}),
      // A carried frame's exclusion was registered at its page start.
      ...(box.registerExclusion === false || frozen
        ? {}
        : {
            flowRegistryDelta: Object.freeze({
              floats: floatingTableRegistryDelta(
                sessionState.floatRegistry,
                Object.freeze([frameEntry]),
                sessionState.floatRegistry.nextParagraphId + 1,
              ),
            }),
          }),
    });
  }
  const candidate: BodyAcquisitionState = {
    ...state,
    floats: [...state.floats],
    pageAnchorPrescanned: new Set(state.pageAnchorPrescanned),
  };
  addUprightBlockExclusionFloats(candidate, request.location, paragraph, request.besideUprightBlocks);
  const plannedTableBox = request.besideUprightBlocks ? uprightRegistrationTableBox(request.besideUprightBlocks) : null;
  const plannedTableBoxes = plannedTableBox ? Object.freeze([plannedTableBox.box]) : undefined;
  applyBodyAcquisitionLocationTo(services, candidate, request.location);
  const publicFloats =
    request.continuation.boundary === null
      ? acquirePublicParagraphFloats(
          sessionState,
          publicAnchorBridge,
          paragraph,
          request.input.source,
          candidate,
        )
      : Object.freeze([]);
  const acquired = acquireBodyParagraphAtLocation(
    candidate,
    paragraph,
    request.input.source,
    request.location,
    request.availableInlineExtentPt,
    request.suppressSpaceBefore,
    request.continuation,
    sessionState.drawingCollisionRegistry.entries,
    request.deferredHostAnchorKeys,
    request.hostAnchorLiftsPt,
    plannedTableBoxes,
    request.foldedSpaceBeforePt,
  );
  const { measured, layout } = acquired;
  const markOnLineGrid =
    measured.markOnly && resolveBodyParagraphLayoutContext(candidate, paragraph).lineGrid.active;
  const allBoundaries = paragraphSourceBoundaries(measured);
  const retainedFloats = retainedBodyParagraphFloatEntries(sessionState, layout, request.deferredHostAnchorKeys);
  const floatEntries = Object.freeze([...publicFloats, ...retainedFloats]);
  // This accepted-collision path is intentionally parser-owned. Hand-built
  // public-model anchors still use the compatibility float bridge (and a
  // public wrapNone run therefore has no collision entry) until the Series
  // B/C bridge removal migrates those runs to the retained OOXML contract.
  const collisionEntries = ownedParagraphAnchorCollisions(layout);
  // `word-vertical-section-upright-block-table`: the drawings whose
  // exclusion was registered when the page started (the registry already
  // holds them), with the geometry this acquisition gives them.
  const uprightDrawingPins = collisionEntries.length === 0 || !state.registeredDrawings?.size
    ? [] : registeredDrawingPins(state.registeredDrawings, layout, collisionEntries);
  return Object.freeze({
    layout,
    ...(acquired.layoutWithCarriedNoteMarginBottom
      ? { layoutWithCarriedNoteMarginBottom: acquired.layoutWithCarriedNoteMarginBottom }
      : {}),
    ...(uprightDrawingPins.length > 0 ? { uprightDrawingPins: Object.freeze(uprightDrawingPins) } : {}),
    blockExtentPt: layout.advancePt,
    fragmentation: measured.markOnly
      ? Object.freeze({ kind: 'indivisible' as const })
      : Object.freeze({
          kind: 'splittable' as const,
          lineEndBoundaries: Object.freeze(allBoundaries),
        }),
    ...(measured.markOnly
      ? {
          markOnLineGrid,
          // Mode 15 retains page-edge grid relief for wrapped marks. Earlier
          // modes keep the full cell when an exclusion overlaps the mark.
          // Sources using `plainLineBoxes` always keep the full cell.
          markGridAfterLeadingPt: (state.layoutSettings.compat.gridEdgeBesideFloatKeepsRelief
            || !markLineWrapped(layout, measured))
            && services.text?.plainLineBoxes !== true
            ? measured.markGridAfterLeadingPt ?? 0 : 0,
          ...(measured.markMultipleLeadingPt ? { markMultipleLeadingPt: measured.markMultipleLeadingPt } : {}),
        }
      : {}),
    ...hostFloatDeferralFacts(state.layoutSettings.compat, layout),
    ...(floatEntries.length === 0 && collisionEntries.length === 0
      ? {}
      : {
          flowRegistryDelta: Object.freeze({
            ...(floatEntries.length === 0
              ? {}
              : {
                  floats: floatingTableRegistryDelta(
                    sessionState.floatRegistry,
                    floatEntries,
                    sessionState.floatRegistry.nextParagraphId + floatEntries.length,
                  ),
                }),
            ...(collisionEntries.length === 0
              ? {}
              : {
                  drawingCollisions: drawingMLCollisionRegistryDelta(
                    sessionState.drawingCollisionRegistry,
                    collisionEntries,
                  ),
                }),
          }),
        }),
  });
}

const flowingNoteRoots = new WeakMap<readonly LayoutStoryBlock[], boolean>();
const flowingSeparatorRoots = new WeakMap<readonly LayoutStoryBlock[], boolean>();

/**
 * `word-vertical-section-upright-block-table`: whether a note story is text
 * that wraps around the page's upright blocks as body text does
 * (NoteLayoutAcquisitionInput.wrapsUprightBlocks): paragraphs only, none of
 * them a frame (§17.3.1.11), shaded or bordered (§17.3.1.31, §17.3.1.24) or
 * holding a drawing, inline or floating (§20.4.2.3, §20.4.2.8). The controls
 * of the rule hold plain text notes; a note table, frame or floating object
 * is placed by its own admission, which takes no upright exclusion, paragraph
 * shading and borders paint the paragraph's whole band, and a continued
 * suffix of a wrapped note does not carry its inline drawings, so such a
 * note keeps the boxes clear instead (library policy).
 */
function noteFlowsAroundUprightBlocks(root: readonly LayoutStoryBlock[], separator = false): boolean {
  const cache = separator ? flowingSeparatorRoots : flowingNoteRoots;
  let flows = cache.get(root);
  if (flows === undefined) {
    flows = root.every((block) => block.type === 'paragraph' && !block.framePr
      // Shading and borders paint the paragraph's whole band, not only the
      // room its lines take beside a table.
      && !block.shading && !block.borders
      // No drawing of any kind: a continued suffix does not carry its
      // drawings, and the controls hold text alone. A separator story is
      // never continued, and its mark is an inline shape.
      && block.runs.every((run) => {
        const drawing = run as Readonly<{ type: string; inline?: boolean }>;
        if (drawing.type === 'anchorHost' || drawing.type === 'image' || drawing.type === 'chart') return false;
        return drawing.type !== 'shape' || (separator && drawing.inline === true);
      }));
    cache.set(root, flows);
  }
  return flows;
}

const anchoredItemDocuments = new WeakMap<LayoutSourceStore, boolean>();

/**
 * `word-vertical-section-upright-block-table`: whether any story of the
 * document (body, header, footer, text box, note, separator) anchors an
 * object that paints outside the text flow: a drawing of any wrap
 * (§20.4.2.3, wrapNone and behind-text ones included), a text frame
 * (§17.3.1.11) or a floating table (§17.4.57). Such an object can lie on the
 * page where wrapped document-end notes would go, and only upright tables
 * are exclusions of the note text, so the notes of such a document keep the
 * boxes clear instead (library policy, not measured: the controls of the
 * rule hold none). One scan of the document's source, kept per source.
 */
function documentHoldsAnchoredItems(source: LayoutSourceStore): boolean {
  let holds = anchoredItemDocuments.get(source);
  if (holds === undefined) {
    holds = source.blocks.sources.some((ref) => {
      const block = source.blocks.resolve(ref) as Readonly<{
        type: string; framePr?: unknown; tblpPr?: unknown;
        runs?: readonly Readonly<{ type: string; anchor?: boolean; inline?: boolean }>[];
      }>;
      if (block.type === 'table') return block.tblpPr !== undefined && block.tblpPr !== null;
      if (block.framePr !== undefined && block.framePr !== null) return true;
      return (block.runs ?? []).some((run) => run.type === 'anchorHost' || run.anchor === true
        || (run.type === 'shape' && run.inline !== true));
    });
    anchoredItemDocuments.set(source, holds);
  }
  return holds;
}

/**
 * `word-vertical-section-upright-block-table`: whether the endnote separator
 * bands flow around upright blocks with the notes. Each separator role must
 * be a story (reserved or selected) that flows as text
 * (noteFlowsAroundUprightBlocks): the library's scalar band has no story to
 * wrap, and a separator table or a bordered or shaded separator paragraph
 * paints its whole band, so such notes keep the boxes clear instead
 * (library policy, not measured).
 */
function endnoteSeparatorsFlowAroundUprightBlocks(source: LayoutSourceStore): boolean {
  const settings = source.bodyLayoutInput.noteLayoutSettings;
  // A producer's reserved separator draws its rule across its whole area.
  if (settings?.reservedSeparatorRoles?.endnote) return false;
  const selected = settings?.endnoteSeparatorStories;
  return (['separator', 'continuationSeparator'] as const).every((role) => {
    const root = selected?.[role]?.root;
    return root !== undefined && noteFlowsAroundUprightBlocks(bodyStoryRoot(source, root), true);
  });
}

/**
 * `word-vertical-section-upright-block-table`: the text exclusions of the
 * current page's upright blocks that document-end notes laid out from their
 * band can meet (NoteLayoutAcquisitionInput.wrapsUprightBlocks), in the notes'
 * story coordinates. Every column of the page is searched: a note paragraph
 * takes those its own lines meet (storyUprightExclusionFloats).
 */
function noteUprightExclusions(
  context: BodySessionDependencies,
  request: Parameters<NonNullable<BodyLayoutSession['layoutNotes']>>[0],
): readonly UprightBlockExclusionEntry[] | undefined {
  if (request.wrapsUprightBlocks !== true) return undefined;
  const band = request.bandTranslationPt;
  if (!band) throw new Error('Notes wrapped around upright blocks require their page position');
  const index = context.state.uprightBlockIndex;
  if (!index || index.exclusionCount === 0) return undefined;
  const { bounds } = request.container;
  const entries = uprightBlockExclusionsAhead(
    index, bounds.yPt + band.yPt,
    Math.min(0, bounds.xPt + band.xPt),
    Math.max(request.section.geometry.pageWidth, bounds.xPt + band.xPt + bounds.widthPt),
  );
  if (entries.length === 0) return undefined;
  return Object.freeze(entries.map(({ exclusion, ordinal }) => Object.freeze({
    ordinal,
    exclusion: Object.freeze({ id: exclusion.id, bounds: Object.freeze({
      ...exclusion.bounds, xPt: exclusion.bounds.xPt - band.xPt, yPt: exclusion.bounds.yPt - band.yPt,
    }) }),
  })));
}

/**
 * `word-vertical-section-upright-block-table`: a note separator rule at
 * block position `ruleYPt` keeps to the room its strip has beside the upright
 * blocks it meets, as the separator paragraph's text does: it starts past
 * every exclusion that covers its start and ends where the next one begins.
 * A rule placed by a laid-out marker is only cut there (the marker already
 * lies in that room, acquireSeparatorBesideUprightBlocks); a rule with no
 * marker (the scalar band, a run-free separator paragraph, a full rule)
 * moves with its start and keeps its length up to `areaEndPt`. A rule left
 * with no room is empty, and no rule is drawn.
 */
function uprightClearedRuleSpan(
  span: Readonly<{ fromXPt: number; toXPt: number }>,
  ruleYPt: number,
  exclusions: readonly UprightBlockExclusionEntry[] | undefined,
  /** The block range [ruleYPt, endYPt) a strip takes, when it is more than
   * the rule's position. */
  endYPt?: number,
  /** Present for a rule with no marker: the end of its area. */
  areaEndPt?: number,
): Readonly<{ fromXPt: number; toXPt: number }> {
  if (!exclusions || exclusions.length === 0) return span;
  const met = exclusions.map(({ exclusion }) => exclusion.bounds)
    .filter((bounds) => endYPt === undefined
      ? bounds.yPt <= ruleYPt && ruleYPt < bounds.yPt + bounds.heightPt
      : bounds.yPt < endYPt && bounds.yPt + bounds.heightPt > ruleYPt);
  if (met.length === 0) return span;
  let fromXPt = span.fromXPt;
  // Each pass moves past at least one exclusion for good.
  for (let moved = true; moved;) {
    moved = false;
    for (const bounds of met) {
      if (bounds.xPt <= fromXPt && fromXPt < bounds.xPt + bounds.widthPt) {
        fromXPt = bounds.xPt + bounds.widthPt;
        moved = true;
      }
    }
  }
  const endXPt = areaEndPt === undefined ? span.toXPt
    : Math.min(areaEndPt, fromXPt + (span.toXPt - span.fromXPt));
  const toXPt = Math.min(endXPt, ...met.filter((bounds) => bounds.xPt > fromXPt).map((bounds) => bounds.xPt));
  return toXPt > fromXPt ? { fromXPt, toXPt } : { fromXPt: span.toXPt, toXPt: span.toXPt };
}

const notesWithPageNumbers = new WeakMap<readonly LayoutStoryBlock[], boolean>();
function noteHasPageNumber(root: readonly LayoutStoryBlock[]): boolean {
  let has = notesWithPageNumbers.get(root);
  if (has === undefined) notesWithPageNumbers.set(root, has = storyHasPaginationFields(root as readonly BodyElement[]));
  return has;
}

function layoutBodyNotes(
  context: BodySessionDependencies,
  request: Parameters<NonNullable<BodyLayoutSession['layoutNotes']>>[0],
): ReturnType<NonNullable<BodyLayoutSession['layoutNotes']>> {
  const {
    services,
    footnotesById,
    endnotesById,
    storyAcquisitionContext,
  } = context;
  if (request.blankLeadingAdvancePt !== undefined
    && (!request.firstOnPage || !Number.isFinite(request.blankLeadingAdvancePt) || request.blankLeadingAdvancePt < 0)) {
    throw new RangeError('Invalid shared note separator advance');
  }
  const notes: NoteLayout[] = [];
  const stack = new NoteStack();
  let first = request.firstOnPage;
  const uprightExclusions = noteUprightExclusions(context, request);
  for (const id of request.referenceIds) {
    const sourceNotes = request.kind === 'footnote' ? footnotesById : endnotesById;
    if (!sourceNotes.has(id)) continue;
    const noteTopPt = stack.topAt(request.container.bounds.yPt);
    const source: SourceRef = {
      story: request.kind,
      storyInstance: id,
      path: [],
    };
    const noteSettings = context.source.bodyLayoutInput.noteLayoutSettings;
    // A producer's reserved stories replace the scalar library band
    // for their note kind. First-on-page ownership is singular; the role
    // (ordinary versus continuing) selects the definition, whose own mark
    // selects Short/Full.
    const reservedRoles = noteSettings?.reservedSeparatorRoles;
    const reservedDefinitions = reservedRoles?.[request.kind];
    const leading = first && reservedDefinitions && request.blankLeadingAdvancePt === undefined
      ? acquireReservedNoteSeparator(context, request, reservedDefinitions[
        request.continuing === true ? 'continuationSeparator' : 'separator'
      ], noteTopPt, request.container.id.includes(':band:')
        ? `${request.kind}:${id}:${request.container.id}:separator`
        : `${request.kind}:${id}:page:${request.pageIndex}:separator`, uprightExclusions)
      : undefined;
    // A selected separator story supplies the band advance and marker geometry
    // for its own role. A missing definition uses the scalar band.
    // Producers that supply reserved roles keep their scalar fallback when
    // no usable story was retained for this kind.
    const ordinaryMode = request.kind === 'footnote' ? noteSettings?.footnoteSeparator : noteSettings?.endnoteSeparator;
    const continuationMode = request.kind === 'footnote'
      ? noteSettings?.footnoteContinuationSeparator : noteSettings?.endnoteContinuationSeparator;
    const selectedDefinitions = request.kind === 'footnote'
      ? noteSettings?.footnoteSeparatorStories : noteSettings?.endnoteSeparatorStories;
    const wordGeometry = (reservedRoles === undefined || selectedDefinitions !== undefined)
      && services.text?.libreOfficeLineBoxes !== true;
    const reuseFootnoteSeparator = wordGeometry && request.kind === 'footnote'
      && noteSettings?.footnoteContinuationUsesSeparator === true;
    const separatorRole = request.continuing === true && !reuseFootnoteSeparator
      ? 'continuationSeparator' : 'separator';
    const selectedDefinition = first && !reservedDefinitions
      && request.blankLeadingAdvancePt === undefined
      ? selectedDefinitions?.[separatorRole]
      : undefined;
    // A page-wide note area (WORD_PAGE_WIDE_FOOTNOTE_AREA /
    // WORD_PAGE_WIDE_ENDNOTE_AREA) spans every column of the section; the
    // separator paragraph and its rule lie in that area.
    const pageWideArea = request.kind === 'footnote'
      ? context.state.layoutSettings.compat.pageWideFootnoteArea
      : context.state.layoutSettings.compat.pageWideEndnoteArea;
    const separatorArea = noteSeparatorArea({
      word: wordGeometry, pageWide: pageWideArea, container: request.container.bounds, columns: request.section.columns,
    });
    const selectedBand = selectedDefinition
      ? acquireSelectedNoteSeparatorBand(context, request, selectedDefinition, noteTopPt, separatorArea, uprightExclusions)
      : undefined;
    const separatorHeightPt = (first ? request.blankLeadingAdvancePt : undefined) ?? (reservedDefinitions
      ? leading?.advancePt ?? 0
      : selectedBand?.advancePt ?? (first ? FOOTNOTE_SEPARATOR_GAP_PT : 0));
    const ruleYPt = noteTopPt + (selectedBand?.ruleOffsetPt ?? separatorHeightPt / 2);
    const storyContainer = {
      ...request.container,
      // Ordinary acquisition is unchanged; only a group rejected by the
      // existing capacity guard may acquire all content with continuation off.
      ...((services.allowFootnoteContinuation === true && request.kind === 'footnote') || request.kind === 'endnote'
        || noteOverflowAllowed(services, request.kind, [id])
        ? { capacity: 'unbounded' as const } : {}),
      id: `${request.container.id}:${request.kind}:${id}`,
      bounds: {
        ...request.container.bounds,
        yPt: noteTopPt + separatorHeightPt,
        heightPt: Math.max(
          0,
          request.container.bounds.yPt +
            request.container.bounds.heightPt -
            noteTopPt -
            separatorHeightPt,
        ),
      },
    };
    // A planned page-final top moves this note's flow top there.
    const plannedTopPt = request.plannedTopsPt?.[noteBandKey(request.container.id, id)];
    const bandTranslationPt = request.bandTranslationPt
      ?? (plannedTopPt === undefined ? undefined : { xPt: 0, yPt: plannedTopPt - noteTopPt });
    const referencePageIndex = request.referencePageIndexOf && noteHasPageNumber(bodyStoryRoot(context.source, source))
      ? request.referencePageIndexOf(id) : undefined;
    const referencePage = referencePageIndex === request.pageIndex ? undefined
      : fieldPageNumber(context.state, referencePageIndex);
    const pageNumber = referencePage
      ? { displayNumber: referencePage.displayPageNumber!, format: referencePage.pageNumberFormat ?? 'decimal' as const } : undefined;
    let story: StoryLayout;
    try {
      story = acquireBodyStoryLayout(storyAcquisitionContext, {
        source,
        pageIndex: request.pageIndex,
        section: request.section,
        container: storyContainer,
        ...(request.sourceStart ? { sourceStart: request.sourceStart } : {}),
        ...(pageNumber ? { pageNumber } : {}),
        ...(bandTranslationPt ? { bandTranslationPt } : {}),
        ...(uprightExclusions ? { uprightExclusions } : {}),
      });
    } catch (error) {
      if (error instanceof FlowCapacityExceededError && error.containerId === storyContainer.id) {
        throw new NoteOverflowRecoveryRequired(request.kind, [id],
          new NoteCapacityExceededError(request.kind, request.pageIndex, request.container.id));
      }
      throw error;
    }
    if (((services.allowFootnoteContinuation === true && request.kind === 'footnote') || request.kind === 'endnote'
      || noteOverflowAllowed(services, request.kind, [id]))
      && story.advancePt > request.section.geometry.pageHeight * bodyLayoutPageLimit(layoutLimitScaleOf(services))) {
      // Match the paginator's physical-page budget before retaining a source
      // that cannot finish within it. This is resource policy, not Office fit.
      throw new Error('Footnote source exceeds the document page budget');
    }
    // ECMA-376 §17.11 reserved stories: the observed bare empty story
    // suppresses rule ink while retaining the existing note band gap.
    const separatorMode = separatorRole === 'continuationSeparator' ? continuationMode : ordinaryMode;
    // ECMA-376 §17.11.1/.23: the marker kind wins over the story role; an
    // absent kind takes the default marks of the producer's geometry.
    const span = noteSeparatorRuleSpan({
      word: wordGeometry,
      kind: request.kind,
      mode: separatorMode,
      continuing: separatorRole === 'continuationSeparator',
      pageWide: pageWideArea,
      // The rule starts at the separator paragraph's own start edge.
      rtl: selectedBand?.bidi === true,
      container: request.container.bounds,
      columns: request.section.columns,
    });
    // A marker laid out in place starts the ordinary rule at its own inline
    // position (after any text before it, from its right edge in a
    // right-to-left paragraph); the continuation rule spans the area.
    // The rule never leaves the area.
    const marker = selectedBand?.marker;
    const areaRightPt = separatorArea.xPt + separatorArea.widthPt;
    // The marker can sit beyond the area (a large indent): its rule edge is
    // clamped into the area and the rule never runs backwards.
    const clampToArea = (xPt: number) => Math.min(areaRightPt, Math.max(separatorArea.xPt, xPt));
    const ruleLengthPt = span.toXPt - span.fromXPt;
    const markedRuleSpan = marker && separatorMode === 'short'
      ? selectedBand?.bidi === true
        ? (() => {
            const toXPt = clampToArea(marker.xPt + marker.widthPt);
            return { fromXPt: Math.max(separatorArea.xPt, toXPt - ruleLengthPt), toXPt };
          })()
        : (() => {
            const fromXPt = clampToArea(marker.xPt);
            return { fromXPt, toXPt: Math.min(areaRightPt, fromXPt + ruleLengthPt) };
          })()
      : span;
    const ruleSpan = uprightClearedRuleSpan(markedRuleSpan, ruleYPt, uprightExclusions, undefined,
      marker && separatorMode === 'short' ? undefined : areaRightPt);
    const ruleSegments = first && !reservedDefinitions && separatorMode !== 'none'
      && request.blankLeadingAdvancePt === undefined
      && (!uprightExclusions || ruleSpan.toXPt > ruleSpan.fromXPt)
      ? Object.freeze([
          Object.freeze({
            edge: 'top' as const,
            from: Object.freeze({ xPt: ruleSpan.fromXPt, yPt: ruleYPt }),
            to: Object.freeze({ xPt: ruleSpan.toXPt, yPt: ruleYPt }),
            // The marker run's resolved colour (§17.3.2.6); automatic is black.
            color: selectedBand?.ruleColor ?? '#000000',
            widthPt: selectedBand ? wordNoteSeparatorRuleWidthPt(selectedBand.markFontSizePt) : 0.5,
            authoredStyle: 'single',
            style: 'solid' as const,
          }),
        ])
      : Object.freeze([]);
    // A separator story with text paints as the note's leading occurrence:
    // its paragraph, then the rule of its in-place marker.
    const separatorParagraphs = selectedBand?.paragraphs;
    const separatorLeading: NoteSeparatorLayout | undefined = separatorParagraphs?.length && selectedDefinition
      ? placeNoteSeparatorOccurrence(Object.freeze({
          role: separatorRole,
          source: selectedDefinition.root,
          flowBounds: Object.freeze({
            xPt: request.container.bounds.xPt, yPt: noteTopPt,
            widthPt: request.container.bounds.widthPt, heightPt: separatorHeightPt,
          }),
          advancePt: separatorHeightPt,
          paragraph: separatorParagraphs[0]!,
          ...(separatorParagraphs.length > 1 ? { followingParagraphs: Object.freeze(separatorParagraphs.slice(1)) } : {}),
          ...(ruleSegments[0] && (separatorMode === 'short' || separatorMode === 'full') ? {
            rule: Object.freeze({ mark: separatorMode, source: selectedDefinition.paragraph, segment: ruleSegments[0] }),
          } : {}),
        }), {
          occurrenceId: request.container.id.includes(':band:')
            ? `${request.kind}:${id}:${request.container.id}:separator`
            : `${request.kind}:${id}:page:${request.pageIndex}:separator`,
          flowDomainId: request.container.id,
          yPt: noteTopPt,
        })
      : undefined;
    const separator = separatorLeading ? Object.freeze([]) : ruleSegments;
    const advancePt = separatorHeightPt + story.advancePt;
    const flowBounds = Object.freeze({
      xPt: request.container.bounds.xPt,
      yPt: noteTopPt,
      widthPt: request.container.bounds.widthPt,
      heightPt: advancePt,
    });
    const note: NoteLayout = Object.freeze({
      kind: 'note',
      ...(request.sourceStart ? { acquisitionSourceStart: request.sourceStart } : {}),
      // A column band (WORD_PER_COLUMN_FOOTNOTE_BANDS) can hold a later part
      // of a note continued from an earlier column of the same page.
      id: request.container.id.includes(':band:')
        ? `${request.kind}:${id}:${request.container.id}`
        : `${request.kind}:${id}:page:${request.pageIndex}`,
      source,
      flowDomainId: request.container.id,
      ordinaryFlow: true,
      flowBounds,
      inkBounds: Object.freeze({
        xPt: Math.min(flowBounds.xPt, story.inkBounds.xPt),
        yPt: Math.min(flowBounds.yPt, story.inkBounds.yPt),
        widthPt:
          Math.max(
            flowBounds.xPt + flowBounds.widthPt,
            story.inkBounds.xPt + story.inkBounds.widthPt,
          ) - Math.min(flowBounds.xPt, story.inkBounds.xPt),
        heightPt:
          Math.max(
            flowBounds.yPt + flowBounds.heightPt,
            story.inkBounds.yPt + story.inkBounds.heightPt,
          ) - Math.min(flowBounds.yPt, story.inkBounds.yPt),
      }),
      clipBounds: request.container.bounds,
      advancePt,
      separator,
      ...(leading ?? separatorLeading ? { leading: leading ?? separatorLeading } : {}),
      story,
    });
    registerFootnoteTableDestination(note, {
      physicalPageIndex: request.pageIndex,
      displayPageNumber: fieldAcquisitionContextOf(services).resolveDestinationPage?.(request.pageIndex)?.displayPageNumber
        ?? request.pageIndex + 1,
      occurrenceId: note.id,
    });
    notes.push(note);
    stack.append(advancePt);
    first = false;
  }
  return Object.freeze(notes);
}

/** A selected separator story that is its mark alone: one left-to-right
 * paragraph without borders or shading whose runs are the marker run, the inline
 * object glued before it and empty text. */
function selectedSeparatorIsBareMark(
  context: BodySessionDependencies,
  definition: SelectedNoteSeparatorDefinitionInput,
): boolean {
  if (definition.paragraphCount !== 1) return false;
  const source = context.source.blocks.resolve(definition.paragraph);
  if (source.type !== 'paragraph' || source.shading || source.borders) return false;
  // A right-to-left rule starts at the mark's far edge, which the room's
  // check does not see: such a story wraps instead.
  if ((source as Readonly<{ bidi?: boolean }>).bidi === true) return false;
  const markerRunIndex = source.runs.findIndex(isNoteSeparatorMarkerRun);
  return markerRunIndex >= 0 && source.runs.every((run, index) => index === markerRunIndex
    || (run.type === 'shape' && index === markerRunIndex - 1)
    || (run.type === 'text' && ((run as Readonly<{ text?: string }>).text ?? '').length === 0));
}

/**
 * `word-vertical-section-upright-block-table`: a note separator story laid
 * out where its strip meets the page's upright blocks (document-end notes,
 * NoteLayoutAcquisitionInput.wrapsUprightBlocks). The separator paragraph
 * takes the room its strip has beside the blocks: below a table that leaves
 * 20.4 pt of room it lies in that room, its rule ending at the column end,
 * while the note lines after it resume past the table (seventeenth set of
 * the rule). Its mark's inline advance is the
 * mark's own (noteSeparatorMarkerAdvancePt), which such a room does not
 * hold, and the drawn rule is cut to its area: so where the story laid out
 * without the blocks meets one and the room past them along its strip is at
 * least `leastRoomPt` (the least room of a strip beside a table), a story
 * that is its mark alone is laid out in that room as its area. In less room,
 * and a story with more than its mark always, it wraps around the blocks
 * like the note text and resumes past them. Returns the story and the
 * container it was laid out in.
 */
function acquireSeparatorBesideUprightBlocks<Container extends FlowContainer>(
  container: Container,
  exclusions: readonly UprightBlockExclusionEntry[] | undefined,
  leastRoomPt: number,
  /** The story is its mark alone (selectedSeparatorIsBareMark): nothing of
   * it but the rule paints, which is cut to the room. A story with text,
   * decorations or more paragraphs wraps around the blocks instead, so that
   * none of its ink leaves the column. */
  bareMark: boolean,
  acquire: (container: Container, exclusions?: readonly UprightBlockExclusionEntry[]) => StoryLayout,
): Readonly<{ story: StoryLayout; container: Container }> {
  if (!exclusions || exclusions.length === 0) return { story: acquire(container), container };
  if (!bareMark) return { story: acquire(container, exclusions), container };
  const plain = acquire(container);
  const startPt = plain.flowBounds.yPt;
  const endPt = startPt + Math.max(plain.advancePt, plain.flowBounds.heightPt);
  const met = exclusions.filter(({ exclusion: { bounds } }) =>
    bounds.yPt < endPt && bounds.yPt + bounds.heightPt > startPt);
  if (met.length === 0) return { story: plain, container };
  const areaStartPt = container.bounds.xPt;
  const room = uprightClearedRuleSpan(
    { fromXPt: areaStartPt, toXPt: areaStartPt + container.bounds.widthPt }, startPt, met,
    endPt,
  );
  if (room.fromXPt > areaStartPt && room.toXPt - room.fromXPt >= leastRoomPt) {
    const narrowed = { ...container, bounds: { ...container.bounds, xPt: room.fromXPt, widthPt: room.toXPt - room.fromXPt } };
    const story = acquire(narrowed);
    // The mark must start inside the room for its rule to draw there: an
    // indent that moves it past the room leaves the story to wrap instead.
    const markInRoom = story.blocks.every((block) => block.kind !== 'paragraph'
      || block.lines.every((line) => line.placements.every((placement) =>
        placement.kind !== 'drawing' || placement.bounds.xPt < room.toXPt)));
    if (markInRoom) return { story, container: narrowed };
  }
  return { story: acquire(container, exclusions), container };
}

/** Acquire one reserved separator story at the band cursor through
 * the shared story/paragraph pipeline and project its page occurrence. An
 * empty, guard-only or fully hidden story owns no flow, so none is retained. */
function acquireReservedNoteSeparator(
  context: BodySessionDependencies,
  request: Parameters<NonNullable<BodyLayoutSession['layoutNotes']>>[0],
  definition: ReservedNoteSeparatorDefinitionInput,
  yPt: number,
  occurrenceId: string,
  uprightExclusions?: readonly UprightBlockExclusionEntry[],
): NoteSeparatorLayout | undefined {
  if (!definition.paragraph || definition.paragraph.hidden) return undefined;
  const container = {
    ...request.container,
    // The separator of a recovered note overflows its page as the note does.
    ...(noteOverflowAllowed(context.services, request.kind, request.referenceIds)
      ? { capacity: 'unbounded' as const } : {}),
    id: `${request.container.id}:${sourceKey(definition.root)}`,
    bounds: {
      ...request.container.bounds,
      yPt,
      heightPt: Math.max(0, request.container.bounds.yPt + request.container.bounds.heightPt - yPt),
    },
  };
  let story: StoryLayout;
  let placed: typeof container = container;
  try {
    // A producer's reserved story wraps around the blocks like text.
    ({ story, container: placed } = acquireSeparatorBesideUprightBlocks(container, uprightExclusions,
      request.section.grid.kind === 'none'
        ? WORD_UPRIGHT_TABLE_LEAST_ROOM_BELOW_NO_GRID_PT : WORD_UPRIGHT_TABLE_LEAST_ROOM_BELOW_PT,
      false,
      (bounds, exclusions) => acquireBodyStoryLayout(context.storyAcquisitionContext, {
        source: definition.root,
        pageIndex: request.pageIndex,
        section: request.section,
        container: bounds,
        ...(exclusions ? { uprightExclusions: exclusions } : {}),
      })));
  } catch (error) {
    if (error instanceof FlowCapacityExceededError && error.containerId === container.id) {
      throw new NoteOverflowRecoveryRequired(request.kind, request.referenceIds,
        new NoteCapacityExceededError(request.kind, request.pageIndex, request.container.id));
    }
    throw error;
  }
  return placeNoteSeparatorOccurrence(
    noteSeparatorOccurrence(definition, story, placed.bounds),
    { occurrenceId, flowDomainId: request.container.id, yPt },
  );
}

/** Acquire one ordinary DOCX selected separator story at the band cursor
 * through the shared story/paragraph pipeline. Returns two retained facts:
 * - `advancePt`, the band height: the paragraph's acquired advance, i.e. its
 *   mark line box under the authored line rule plus authored spacing before
 *   and after (§17.3.1.33 places that spacing outside the paragraph's lines).
 * - `ruleOffsetPt`: the midpoint of the acquired mark line box, measured from
 *   the story's own top in its acquisition frame, so it applies at whatever
 *   band y it is placed. §17.11.23 places the separator mark in its run; a
 *   run-free paragraph (no marker) uses its mark-only line box. The midpoint is the
 *   library's existing rule placement, not an Office glyph-baseline
 *   observation.
 * No paragraph layout is retained: the closed run-free shape has neither text
 * nor paragraph ink. */
/**
 * §17.3.1.14 keepNext keeps a paragraph on the page of the next paragraph's
 * first line, and that line can only start there with the first fragment the
 * next paragraph's own rules place there: all of it under keepLines
 * (§17.3.1.15), and under widow control (§17.3.1.44, on when omitted) the
 * first lines that leave no orphan or widow. Returned only when that fragment
 * is more than the first line.
 */
function keptLeadFacts(
  layout: ParagraphLayout,
  element: Readonly<{ keepLines?: boolean; widowControl?: boolean; spaceAfter?: number }>,
  leadLineBoxExtentPt: number,
  reservedLeadLineBoxExtentPt: number,
): Readonly<{
  keptLeadExtentPt?: number;
  reservedKeptLeadExtentPt?: number;
  keptLeadParagraph?: ParagraphLayout;
  keptLeadCompletes?: boolean;
  keptLeadFootnoteReferenceIds?: readonly string[];
}> {
  const total = layout.lines.length;
  if (total < 2) return {};
  let lineEnd = 1;
  if (element.keepLines === true) lineEnd = total;
  else if (element.widowControl !== false) {
    while (lineEnd < total && (lineEnd === 1 || total - lineEnd === 1)) lineEnd += 1;
  }
  if (lineEnd === 1) return {};
  // The slice the selector would place, charged as it charges a fragment
  // (paragraph-pagination.ts): the paginator adds the grid allowance
  // (WORD_GRID_LINE_CONTENT_FIT_ADMISSION) and, for a completing fragment,
  // the vertical final-line admission.
  const completes = lineEnd === total;
  const slice = completes ? layout : sliceParagraphLayout(layout, engineContinuation({
    lineStart: 0, lineEnd, continuesFromPrevious: false, continuesOnNext: true,
  }));
  const lineBoxExtentPt = completes
    ? wordFinalParagraphAdmissionExtentPt({
        advancePt: layout.advancePt,
        retainedSpaceAfterPt: layout.spacing.afterPt,
        authoredSpaceAfterPt: element.spaceAfter ?? 0,
      })
    : slice.advancePt;
  const keptLeadExtentPt = Math.max(leadLineBoxExtentPt,
    libreOfficeProportionalLineAdmissionExtentPt(slice, lineBoxExtentPt, true));
  // WORD_AUTO_MULTIPLE_LINE_PAGE_FIT: the extent at a reserved page bottom.
  const reservedKeptLeadExtentPt = Math.max(reservedLeadLineBoxExtentPt,
    libreOfficeProportionalLineAdmissionExtentPt(slice, lineBoxExtentPt, false));
  return {
    keptLeadExtentPt,
    ...(reservedKeptLeadExtentPt !== keptLeadExtentPt ? { reservedKeptLeadExtentPt } : {}),
    keptLeadParagraph: slice,
    keptLeadCompletes: completes,
    keptLeadFootnoteReferenceIds: footnoteIdsInRetainedLines(slice.lines),
  };
}

function acquireSelectedNoteSeparatorBand(
  context: BodySessionDependencies,
  request: Parameters<NonNullable<BodyLayoutSession['layoutNotes']>>[0],
  definition: SelectedNoteSeparatorDefinitionInput,
  yPt: number,
  area: Readonly<{ xPt: number; widthPt: number }>,
  uprightExclusions?: readonly UprightBlockExclusionEntry[],
): Readonly<{
  advancePt: number;
  ruleOffsetPt: number;
  markFontSizePt: number;
  bidi: boolean;
  /** The marker laid out in place (text around it). */
  marker?: Readonly<{ xPt: number; widthPt: number }>;
  /** The marker run's authored colour as `#RRGGBB`; absent when automatic. */
  ruleColor?: string;
  /** The story's paragraphs, when it paints text. */
  paragraphs?: readonly ParagraphLayout[];
}> {
  const container = {
    ...request.container,
    // The separator of a recovered note overflows its page as the note does.
    ...(noteOverflowAllowed(context.services, request.kind, request.referenceIds)
      ? { capacity: 'unbounded' as const } : {}),
    id: `${request.container.id}:${sourceKey(definition.root)}`,
    bounds: {
      ...request.container.bounds,
      xPt: area.xPt,
      widthPt: area.widthPt,
      yPt,
      heightPt: Math.max(0, request.container.bounds.yPt + request.container.bounds.heightPt - yPt),
    },
  };
  let story: StoryLayout;
  try {
    ({ story } = acquireSeparatorBesideUprightBlocks(container, uprightExclusions,
      WORD_UPRIGHT_TABLE_LEAST_ROOM_BELOW_NO_GRID_PT,
      selectedSeparatorIsBareMark(context, definition),
      (bounds, exclusions) => acquireBodyStoryLayout(context.storyAcquisitionContext, {
        source: definition.root,
        pageIndex: request.pageIndex,
        // word-note-separator-off-grid: keep the section frame and direction.
        // Numbered notes are acquired separately with the original section grid.
        section: { ...request.section, grid: { kind: 'none', linePitchPt: null, charSpacePt: null } },
        container: bounds,
        ...(exclusions ? { uprightExclusions: exclusions } : {}),
      })));
  } catch (error) {
    if (error instanceof FlowCapacityExceededError && error.containerId === container.id) {
      throw new NoteOverflowRecoveryRequired(request.kind, request.referenceIds,
        new NoteCapacityExceededError(request.kind, request.pageIndex, request.container.id));
    }
    throw error;
  }
  const paragraphs = story.blocks.filter((block): block is ParagraphLayout => block.kind === 'paragraph');
  if (paragraphs.length !== story.blocks.length || paragraphs.length !== definition.paragraphCount) {
    throw new Error('A note separator story must acquire its paragraphs');
  }
  const markerIndex = definition.paragraph.path[0] ?? 0;
  const paragraph = paragraphs[markerIndex]!;
  const source = context.source.blocks.resolve(definition.paragraph);
  if (source.type !== 'paragraph') throw new Error('A note separator story paragraph must be a paragraph');
  const bidi = (source as Readonly<{ bidi?: boolean }>).bidi === true;
  if (paragraphs.length === 1 && source.runs.length === 0) {
    // The run-free paragraph acquires no text line: its mark-only line box is
    // the paragraph mark bounds (spacing before excluded, line rule applied).
    const box = paragraph.lines.length === 0 && !paragraph.paragraphMark?.hidden
      ? paragraph.paragraphMark?.bounds : undefined;
    if (!box) throw new Error('A note separator story must acquire exactly one visible mark line');
    // WORD_NOTE_SEPARATOR_GEOMETRY: the rule sits an eighth of the mark's
    // font size below the middle of its line box.
    const markFontSizePt = context.state.acquisitionInputs.paragraphMarkShapeInput(source)?.fontSizePt
      ?? source.defaultFontSize ?? 10;
    return Object.freeze({
      advancePt: story.advancePt,
      ruleOffsetPt: box.yPt + box.heightPt / 2 - story.flowBounds.yPt
        + wordNoteSeparatorRuleDropPt(markFontSizePt),
      markFontSizePt,
      bidi,
      // Its borders and shading still paint.
      ...(paragraph.borders.length > 0 || paragraph.shading !== undefined ? { paragraphs } : {}),
    });
  }
  // The marker laid out in place: its inline object's line and position
  // carry the rule; the story's text paints around it. A story without a
  // marker draws no rule (its mark is None) and paints its text.
  // The marker's inline object is the run glued before its metrics run;
  // inline pictures of the story are drawings too.
  const markerRunIndex = source.runs.findIndex(isNoteSeparatorMarkerRun);
  const markerDrawingIds = new Set(paragraph.drawings
    .filter((drawing) => markerRunIndex > 0 && drawing.source.path.at(-1) === markerRunIndex - 1)
    .map((drawing) => drawing.id));
  let marker: Readonly<{ line: typeof paragraph.lines[number]; xPt: number; widthPt: number }> | undefined;
  for (const line of paragraph.lines) {
    for (const placement of line.placements) {
      if (placement.kind === 'drawing' && markerDrawingIds.has(placement.drawingId)) {
        marker = { line, xPt: placement.bounds.xPt, widthPt: placement.bounds.widthPt };
      }
    }
  }
  const markerRun = markerRunIndex < 0 ? undefined : source.runs[markerRunIndex];
  if (!marker || !markerRun) {
    if (markerRun) throw new Error('A note separator story must lay its marker out');
    return Object.freeze({ advancePt: story.advancePt, ruleOffsetPt: 0, markFontSizePt: 10, bidi, paragraphs });
  }
  // The size its line is laid out with: the complex-script size (§17.3.2.39
  // szCs) for an rtl or cs marker run, as for any such run's text.
  const markerSizes = markerRun as Readonly<{ fontSize?: number; fontSizeCs?: number; rtl?: boolean; cs?: boolean; color?: string | null }>;
  const authoredColor = typeof markerSizes.color === 'string' ? markerSizes.color.replace(/^#/u, '') : '';
  const ruleColor = /^[0-9A-Fa-f]{6}$/u.test(authoredColor) ? `#${authoredColor.toUpperCase()}` : undefined;
  const markFontSizePt = (markerSizes.rtl === true || markerSizes.cs === true
    ? markerSizes.fontSizeCs ?? markerSizes.fontSize : markerSizes.fontSize) ?? 10;
  const box = marker.line.bounds;
  // Content beside the marker paints with the story: text (symbols
  // included), a field (its result or computed value), an inline picture, or
  // paragraph borders and shading. Line breaks, empty text and the marker's own inline object
  // only shape the lines.
  const hasText = paragraphs.length > 1
    || paragraphs.some((laid) => laid.borders.length > 0 || laid.shading !== undefined)
    || source.runs.some((run, index) => run.type === 'field' || run.type === 'image'
      || (run.type === 'shape' && index !== markerRunIndex - 1)
    || (run.type === 'text' && !isNoteSeparatorMarkerRun(run)
      && ((run as Readonly<{ text?: string }>).text ?? '').length > 0));
  return Object.freeze({
    advancePt: story.advancePt,
    ruleOffsetPt: box.yPt + box.heightPt / 2 - story.flowBounds.yPt
      + wordNoteSeparatorRuleDropPt(markFontSizePt),
    markFontSizePt,
    bidi,
    marker: Object.freeze({ xPt: marker.xPt, widthPt: marker.widthPt }),
    ...(ruleColor ? { ruleColor } : {}),
    ...(hasText ? { paragraphs } : {}),
  });
}

/** WORD_HOST_FLOAT_BOTTOM_MARGIN_DEFERRAL applies in compatibility mode 15,
 * with or without a document line grid (§17.6.5), and
 * WORD_HOST_ANCHOR_LINE_DEFERRAL in every mode. */
function hostFloatDeferralFacts(
  compat: Readonly<{ hostFloatBottomMarginDeferral: boolean; hostAnchorLineDeferral: string }>,
  layout: ParagraphLayout,
): Readonly<{ hostFloatsByLine?: readonly (readonly HostFloatAnchor[])[] }> {
  if (!compat.hostFloatBottomMarginDeferral && compat.hostAnchorLineDeferral === 'none') return {};
  const byLine = hostWrappingFloatsByLine(layout);
  return byLine.some((floats) => floats.length > 0) ? { hostFloatsByLine: byLine } : {};
}

/**
 * `word-vertical-section-upright-block-table`: the wrapped drawings a
 * keepNext paragraph after the first of its keep set anchors
 * (uprightPrecedingDrawings). `layout` is the paragraph as measured where
 * the keep set places it (the request's location is past the paragraphs
 * before it), so a drawing positioned relative to its paragraph, line or
 * character lies where the placement of the table after the keep set
 * meets it.
 */
function keptParagraphDrawings(
  context: BodySessionDependencies,
  layout: ParagraphLayout,
  publicFloats: readonly FloatRegistryEntryPt[],
): LayoutRect[] {
  const { state, sessionState } = context;
  // Only an upright block table reads them (bodyUprightBlockLookAhead).
  if (layout.drawings.length === 0 || !state.verticalPhys || !uprightBlockPaginates(state.verticalPhys)) return [];
  return uprightPrecedingDrawings(
    [...publicFloats, ...retainedBodyParagraphFloatEntries(sessionState, layout)], layout,
  );
}

type MeasureFollowingBlock = NonNullable<BodyLayoutSession['measureFollowingBlock']>;

/** A table that fits the page whole, on a page without floats, measures the
 * same wherever it starts there. Every heading of a page looks at the tables
 * below it, so that each is measured once per flow domain. */
function withWholeTablesMeasuredOnce(
  measure: MeasureFollowingBlock, pageHasFloats: () => boolean,
): MeasureFollowingBlock {
  const measured = new WeakMap<object, Readonly<{ request: Parameters<MeasureFollowingBlock>[0]; result: ReturnType<MeasureFollowingBlock> }>>();
  return (request) => {
    if (request.input.kind === 'paragraph' || request.precedingFloats || pageHasFloats()) return measure(request);
    const fits = (extentPt: number) => extentPt
      <= request.location.availableBounds.heightPt - (request.precedingFootnoteReservePt ?? 0);
    const known = measured.get(request.input);
    if (known && known.request.location.flowDomainId === request.location.flowDomainId
      && known.request.availableInlineExtentPt === request.availableInlineExtentPt
      && known.request.freshPageBlockExtentPt === request.freshPageBlockExtentPt
      && fits(known.result.fullExtentPt)) return known.result;
    const result = measure(request);
    if (result.keptAboveRows && fits(result.fullExtentPt)) measured.set(request.input, Object.freeze({ request, result }));
    return result;
  };
}

function measureFollowingBodyBlock(
  context: BodySessionDependencies,
  request: Parameters<NonNullable<BodyLayoutSession['measureFollowingBlock']>>[0],
  tableOperations: Parameters<typeof measureBodyTableEntry>[2],
): ReturnType<NonNullable<BodyLayoutSession['measureFollowingBlock']>> {
  const {
    dependencies,
    services,
    state,
    sessionState,
    effectiveTablePositioning,
  } = context;
  const precedingFloats = request.precedingFloats ?? [];
  const candidate: BodyAcquisitionState = {
    ...state,
    floats: [...state.floats, ...precedingFloats.map(registeredFloatRect)],
    floatParaSeq: state.floatParaSeq + precedingFloats.length,
    // A paragraph acquires no body table: only a table needs its own index.
    ...(request.input.kind === 'paragraph' ? {}
      : { retainedTablesBySourceIndex: new Map(state.retainedTablesBySourceIndex) }),
  };
  applyBodyAcquisitionLocationTo(services, candidate, request.location);
  if (request.input.kind !== 'paragraph' && candidate.verticalPhys
    && uprightBlockPaginates(candidate.verticalPhys)) {
    // `word-vertical-section-upright-block-table`: what an upright block
    // table (a table, or the tables of one logical table) needs of the block
    // axis to start after the keep set before it. It adds no flow advance,
    // so it needs none of the block extent, here or on a fresh page; but its
    // placement can start a fresh region (too wide for the block extent
    // left, too tall for the inline extent below its start, or moved past
    // the page to clear an earlier table), and the keep set then has to
    // start there with it. The placement itself decides
    // (bodyUprightBlockLookAhead).
    // The block extent left after the keep set and the notes it refers to,
    // which the placement after them has (the paginator takes their reserve
    // from the table's location).
    const afterKeepSet = request.location;
    const reservePt = request.precedingFootnoteReservePt ?? 0;
    const reached = reservePt > 0 ? Object.freeze({
      ...afterKeepSet,
      availableBounds: Object.freeze({
        ...afterKeepSet.availableBounds,
        heightPt: Math.max(0, afterKeepSet.availableBounds.heightPt - reservePt),
      }),
    }) : afterKeepSet;
    const upright = bodyUprightBlockLookAhead(context, {
      input: request.input,
      location: reached,
      availableInlineExtentPt: request.availableInlineExtentPt,
      availableBlockExtentPt: reached.availableBounds.heightPt,
      freshPageBlockExtentPt: request.freshPageBlockExtentPt ?? Number.POSITIVE_INFINITY,
      pageHasContent: true,
      ...(request.lastColumnOfPage === undefined ? {} : { lastColumnOfPage: request.lastColumnOfPage }),
      ...(request.precedingDrawings ? { precedingDrawings: request.precedingDrawings } : {}),
    }, tableOperations);
    if (upright) {
      return Object.freeze({
        fullExtentPt: 0,
        leadContentExtentPt: 0,
        ...(upright.startsHere ? {} : { startsFreshRegion: true as const }),
        ...(upright.blockEndPt === undefined ? {} : { uprightBlockEndPt: upright.blockEndPt }),
        fullFootnoteReferenceIds: upright.footnoteReferenceIds,
        leadFootnoteReferenceIds: footnoteIdsInRetainedSlice({
          ...upright.layout,
          rows: upright.layout.rows.slice(0, 1),
        }),
      });
    }
  }
  // The room left after the keep set and the notes it refers to.
  const keptLead = (retained: RetainedTableAcquisition) => {
    const { input, location, availableInlineExtentPt } = request;
    if (input.kind === 'paragraph' || request.freshPageBlockExtentPt === undefined) return null;
    return keptTableLead({ ...context, state: candidate }, {
      input,
      location,
      availableInlineExtentPt,
      availableBlockExtentPt: Math.max(0, location.availableBounds.heightPt - (request.precedingFootnoteReservePt ?? 0)),
      freshPageBlockExtentPt: request.freshPageBlockExtentPt,
      pageHasContent: true,
      ...(request.lastColumnOfPage === undefined ? {} : { lastColumnOfPage: request.lastColumnOfPage }),
    }, tableOperations, retained);
  };
  if (request.input.kind === 'adjacent-table-group') {
    // A logical table of a vertical section is upright, as when it is
    // measured (body-table-measurement.ts measureUprightTable).
    const groupState = candidate.verticalPhys ? { ...candidate, uprightPhysicalTable: true } : candidate;
    const records = computeAdjacentTablePtLayouts(groupState, request.input.tables.map((tableInput) => {
      const table = sourceElement(dependencies.source, tableInput.source);
      if (table.type !== 'table') throw new Error('Following table source kind mismatch');
      return { table, sourceIndex: tableInput.source.path[0]! };
    }), request.availableInlineExtentPt);
    const combinedInput = ordinaryAcquisitionInputForAdjacentGroup(
      combineAdjacentTableLayoutInputs(
        request.input.logicalSequenceId,
        records.map((record) => record.input),
      ),
    );
    const layout = layoutRetainedTableInput(
      combinedInput,
      {
        container: {
          id: request.location.flowDomainId,
          kind: 'body',
          bounds: request.location.availableBounds,
        },
        cursor: request.location.cursorPt,
        availableBounds: request.location.availableBounds,
      },
      services,
    ).layout;
    const combined: RetainedTableAcquisition = {
      input: combinedInput,
      layout,
      // ast-grep-ignore: no-plain-object-string-map -- keys are library-generated table flow ids.
      nestedById: Object.assign({}, ...records.map((record) => record.nestedById)),
      floatingTables: [],
    };
    const ownerExtents = ownerSegmentedFlowExtents(
      combined,
      request.availableInlineExtentPt,
      services,
    );
    return Object.freeze({
      fullExtentPt: ownerExtents?.fullExtentPt ?? layout.advancePt,
      leadContentExtentPt: ownerExtents?.leadContentExtentPt
        ?? layout.rows[0]?.advancePt ?? layout.advancePt,
      ...keptLead(combined),
      fullFootnoteReferenceIds: footnoteIdsInRetainedSlice(layout),
      leadFootnoteReferenceIds: footnoteIdsInRetainedSlice({
        ...layout,
        rows: layout.rows.slice(0, 1),
      }),
    });
  }
  const element = sourceElement(dependencies.source, request.input.source);
  if (request.input.kind === 'paragraph') {
    if (element.type !== 'paragraph') throw new Error('Following paragraph source kind mismatch');
    addUprightBlockExclusionFloats(candidate, request.location, element);
    // As measureParagraph acquires its floats, so that its wrapped drawings
    // are known to an upright table the keep set ends with.
    const publicFloats = acquirePublicParagraphFloats(
      sessionState, context.publicAnchorBridge, element, request.input.source, candidate,
    );
    const { layout } = acquireBodyParagraphAtLocation(
      candidate,
      element,
      request.input.source,
      request.location,
      request.availableInlineExtentPt,
      request.suppressSpaceBefore ?? false,
      undefined,
      sessionState.drawingCollisionRegistry.entries,
    );
    const firstLine = layout.lines[0];
    // Use the same retained first-line slice as fragment selection.
    const leadFragment = !firstLine?.gridAfterLeadingPt ? undefined
      : layout.lines.length === 1 ? layout : sliceParagraphLayout(layout, engineContinuation({
      lineStart: 0, lineEnd: 1,
      continuesFromPrevious: false, continuesOnNext: layout.lines.length > 1,
    }));
    // LIBREOFFICE_PROPORTIONAL_LINE_PAGE_FIT: the first line's overhang may
    // hang below the page bottom as when it is the last line placed there.
    // The overhang applies only when nothing retained follows the line
    // (a single-line paragraph's bottom border or padding keeps it).
    // WORD_AUTO_MULTIPLE_LINE_PAGE_FIT: the keep set's page bottom is known
    // only to the paginator, so the extents for a reserved bottom (no Word
    // overhang) are kept beside them when they differ.
    const firstLineEndPt = firstLine
      ? firstLine.bounds.yPt + firstLine.advancePt - layout.flowBounds.yPt : layout.advancePt;
    const leadExtentAt = (pageBottomIsNoteFree: boolean): number => {
      const overhangPt = pageEdgeOverhangOf(firstLine ?? layout.paragraphMark, pageBottomIsNoteFree);
      return !(overhangPt > 0) ? firstLineEndPt
        : firstLine && layout.lines.length > 1 ? firstLineEndPt - overhangPt
        // A single-line successor: the selector's own completing extent
        // (WORD_TRAILING_SPACE_AFTER_FIT_ADMISSION, then the overhang), so a
        // retained bottom border or padding is still charged.
        : libreOfficeProportionalLineAdmissionExtentPt(layout, wordFinalParagraphAdmissionExtentPt({
          advancePt: layout.advancePt,
          retainedSpaceAfterPt: layout.spacing.afterPt,
          authoredSpaceAfterPt: element.spaceAfter ?? 0,
        }), pageBottomIsNoteFree);
    };
    const leadLineBoxExtentPt = leadExtentAt(true);
    const reservedLeadLineBoxExtentPt = leadExtentAt(false);
    return Object.freeze({
      fullExtentPt: layout.advancePt,
      // keepNext admits the successor's first content line, including
      // any retained wrap displacement before that line begins. Apply the
      // terminal grid-leading allowance only after the paginator knows the
      // keep set's complete reserve; earlier members keep their full advances.
      leadContentExtentPt: leadLineBoxExtentPt,
      ...(reservedLeadLineBoxExtentPt !== leadLineBoxExtentPt
        ? { reservedLeadContentExtentPt: reservedLeadLineBoxExtentPt } : {}),
      ...(leadFragment ? {
        leadGridParagraph: leadFragment,
        wholeParagraphHasPlacements: layout.lines.some(line => line.placements.length > 0),
      } : {}),
      fullFootnoteReferenceIds: footnoteIdsInRetainedSlice(layout),
      leadFootnoteReferenceIds: firstLine ? footnoteIdsInRetainedLines([firstLine]) : [],
      ...keptLeadFacts(layout, element, leadLineBoxExtentPt, reservedLeadLineBoxExtentPt),
      lineCount: layout.lines.length,
      pageOwnedAnchorKeysByLine: pageOwnedAnchorKeysByLine(layout),
      ...hostFloatDeferralFacts(candidate.layoutSettings.compat, layout),
      ...(() => {
        const precedingDrawings = keptParagraphDrawings(context, layout, publicFloats);
        return precedingDrawings.length > 0 ? { precedingDrawings: Object.freeze(precedingDrawings) } : {};
      })(),
      ...(() => {
        const floats = [...publicFloats, ...retainedBodyParagraphFloatEntries(sessionState, layout)];
        return floats.length > 0 ? { floats: Object.freeze(floats) } : {};
      })(),
    });
  }
  if (element.type !== 'table') throw new Error('Following table source kind mismatch');
  const sourceIndex = request.input.source.path[0]!;
  // The same upright physical acquisition owner as actual measurement
  // (bodyTableAcquisitionState), so lookahead sizes the table, and its owner
  // segments, exactly as it will be measured on the page.
  const tableState = bodyTableAcquisitionState(candidate, element, effectiveTablePositioning);
  computeTablePtLayout(tableState, element, request.availableInlineExtentPt, sourceIndex);
  const acquisition = retainedTableRecord(tableState, sourceIndex).acquisition;
  const layout = acquisition.layout;
  const ownerExtents = tableState.uprightPhysicalTable === true
    ? uprightTableFlowExtents(acquisition)
    : ownerSegmentedFlowExtents(
      acquisition,
      request.availableInlineExtentPt,
      services,
    );
  return Object.freeze({
    fullExtentPt: ownerExtents?.fullExtentPt ?? layout.advancePt,
    leadContentExtentPt: ownerExtents?.leadContentExtentPt
      ?? layout.rows[0]?.advancePt ?? layout.advancePt,
    ...keptLead(acquisition),
    fullFootnoteReferenceIds: footnoteIdsInRetainedSlice(layout),
    leadFootnoteReferenceIds: footnoteIdsInRetainedSlice({
      ...layout,
      rows: layout.rows.slice(0, 1),
    }),
  });
}

/** In a vertical section positionH runs along the block axis, where the
 * `column` and `character` references follow the anchor paragraph
 * (`word-vertical-section-flow-anchor-frames`), so the page-start prescan
 * cannot place them before that paragraph is acquired. */
function isBlockAxisHostReference(relativeFrom: string | null | undefined): boolean {
  return relativeFrom === 'column' || relativeFrom === 'character';
}

function prescanBodyPageAnchors(
  context: BodySessionDependencies,
  request: Parameters<NonNullable<BodyLayoutSession['prescanPageAnchors']>>[0],
): ReturnType<NonNullable<BodyLayoutSession['prescanPageAnchors']>> {
  const {
    dependencies,
    services,
    state,
    sessionState,
    publicAnchorBridge,
  } = context;
  const geometry = request.location.section.geometry;
  const marginTopPt = bodyMarginInsetPt(geometry.marginTop);
  const marginBottomPt = bodyMarginInsetPt(geometry.marginBottom);
  const frames = Object.freeze({
    page: Object.freeze({
      xPt: 0,
      yPt: 0,
      widthPt: geometry.pageWidth,
      heightPt: geometry.pageHeight,
    }),
    margin: Object.freeze({
      xPt: geometry.marginLeft,
      yPt: marginTopPt,
      widthPt: Math.max(0, geometry.pageWidth - geometry.marginLeft - geometry.marginRight),
      heightPt: Math.max(0, geometry.pageHeight - marginTopPt - marginBottomPt),
    }),
    column: Object.freeze({
      xPt: request.location.availableBounds.xPt,
      yPt: marginTopPt,
      widthPt: request.availableInlineExtentPt,
      heightPt: Math.max(0, geometry.pageHeight - marginTopPt - marginBottomPt),
    }),
    paragraph: null,
    line: null,
    character: null,
    pageParity: request.location.pageIndex % 2 === 0 ? ('odd' as const) : ('even' as const),
    pageBandDistances: Object.freeze({
      headerPt: geometry.headerDistance,
      footerPt: geometry.footerDistance,
    }),
  });
  const publicParagraphs = new Set<ParagraphLayoutSource>();
  const paragraphKey = (source: SourceRef) =>
    `${source.story}:${source.storyInstance}:${source.path.join('.')}`;
  const paragraphIds = new Map<string, number>();
  const paragraphIdFor = (source: SourceRef): number => {
    const key = paragraphKey(source);
    if (!paragraphIds.has(key)) {
      paragraphIds.set(key, sessionState.floatRegistry.nextParagraphId + paragraphIds.size);
    }
    return paragraphIds.get(key)!;
  };
  // `word-vertical-section-upright-block-table`: in a section that lays
  // block tables out upright, a drawing registered when the page starts is
  // placed here as its paragraph's own acquisition places it
  // (anchorObstacleMove): clear of the upright tables in place (the page's
  // pins) and of the drawings it may not overlap, in one search. Those
  // drawings are the ones accepted on the page so far and the ones this
  // prescan placed before it for the same or an earlier paragraph; a drawing
  // of an earlier paragraph that is positioned from its text is not known
  // yet. A drawing pinned by an earlier layout of the page is registered
  // with the geometry that layout acquired, and its paragraph places it
  // exactly there (request.drawingPins). Null outside such a section.
  //
  // The drawings placed so far are kept in a two-axis index of their own
  // (the page index's drawing cells), so a search reads the drawings near
  // its current place, not every drawing of the page.
  type Placed = { anchorIndex: number; exclusion: LayoutRect; frame: LayoutRect; registeredFrame: LayoutRect };
  const placed: Placed[] = [];
  const placedCollisions = new WeakMap<object, DrawingMLCollisionEntryPt>();
  // Built for the first search that asks: the drawings accepted on the page
  // so far (of earlier paragraphs), then those placed here.
  let placedIndex: UprightBlockPageIndex | null = null;
  let acceptedRecorded = false;
  const recordPlaced = (paragraphIndex: number, collision: DrawingMLCollisionEntryPt): void => {
    const drawing: Placed = {
      anchorIndex: paragraphIndex, exclusion: collision.bounds, frame: collision.bounds, registeredFrame: collision.bounds,
    };
    placedCollisions.set(drawing, collision);
    placed.push(drawing);
    if (placedIndex) addUprightPageDrawing(placedIndex, drawing, uprightDrawingLimits(state));
  };
  const recordAccepted = (): void => {
    if (acceptedRecorded) return;
    acceptedRecorded = true;
    const accepted = sessionState.drawingCollisionRegistry.entries;
    for (let at = 0; at < accepted.length; at += 1) recordPlaced(-1, accepted[at]!);
  };
  const placedNear = (rect: LayoutRect) => {
    recordAccepted();
    if (!placedIndex) {
      placedIndex = emptyUprightBlockPageIndex();
      for (let at = 0; at < placed.length; at += 1) {
        addUprightPageDrawing(placedIndex, placed[at]!, uprightDrawingLimits(state));
      }
    }
    return uprightPageDrawingsNear(
      placedIndex, rect.yPt, rect.yPt + rect.heightPt, rect.xPt, rect.xPt + rect.widthPt,
    );
  };
  const placeAmongObstacles = (
    anchor: Readonly<{ occurrenceId: string; paragraphSource: SourceRef }>,
    drawing: Readonly<{
      rect: LayoutRect;
      exclusionBounds: LayoutRect;
      horizontalOwnership: 'page' | 'host';
      verticalOwnership: 'page' | 'host';
      wrapped: boolean;
      behavior: Readonly<{ allowOverlap: boolean | null; relativeHeight: number | null }>;
    }>,
  ): Readonly<{ move: Readonly<{ xPt: number; yPt: number }> | null; pin?: UprightDrawingPin }> => {
    if (anchor.paragraphSource.path.length !== 1 || isPageObjectSource(anchor.paragraphSource)
      || !state.verticalPhys || !uprightBlockPaginates(state.verticalPhys)) return { move: null };
    const paragraphIndex = anchor.paragraphSource.path[0]!;
    const { allowOverlap, relativeHeight } = drawing.behavior;
    const pin = request.drawingPins?.get(anchor.occurrenceId);
    if (pin) {
      if (!state.pinnedAnchorFrames) state.pinnedAnchorFrames = new Map();
      state.pinnedAnchorFrames.set(anchor.occurrenceId, pin.bounds);
    }
    const blockersAmong = (candidates: readonly Readonly<{ anchorIndex: number }>[]) => anchorCollisionBlockers({
      occurrenceId: anchor.occurrenceId,
      allowOverlap: allowOverlap!,
      relativeHeight: relativeHeight!,
      verticalOwnership: drawing.verticalOwnership,
      externalCollisions: candidates.flatMap((placed) =>
        placed.anchorIndex < paragraphIndex ? [placedCollisions.get(placed)!] : []),
      sameParagraphCollisions: candidates.flatMap((placed) =>
        placed.anchorIndex === paragraphIndex ? [placedCollisions.get(placed)!] : []),
    });
    const move = pin || allowOverlap === null || relativeHeight === null ? null : anchorObstacleMove({
      occurrenceId: anchor.occurrenceId,
      rect: drawing.rect,
      exclusionBounds: drawing.exclusionBounds,
      blockers: () => {
        if (allowOverlap) return [];
        recordAccepted();
        return blockersAmong(placed);
      },
      near: (current) => allowOverlap ? [] : blockersAmong(placedNear(current)).map((blocker) => blocker.bounds),
      inlineEndPt: state.pageWidth,
      blockEndPt: state.pageH,
      ...(drawing.wrapped ? {
        uprightTables: { index: state.uprightBlockIndex, clearancePt: WORD_UPRIGHT_TABLE_TEXT_CLEARANCE_PT },
      } : {}),
    });
    const collision = Object.freeze({
      occurrenceId: anchor.occurrenceId,
      bounds: pin ? pin.bounds : move && (move.xPt !== 0 || move.yPt !== 0)
        ? Object.freeze({ ...drawing.rect, xPt: drawing.rect.xPt + move.xPt, yPt: drawing.rect.yPt + move.yPt })
        : drawing.rect,
      horizontalOwnership: drawing.horizontalOwnership,
      verticalOwnership: drawing.verticalOwnership,
      ...(relativeHeight === null ? {} : { relativeHeight }),
    });
    recordPlaced(paragraphIndex, collision);
    return pin ? { move: null, pin } : { move };
  };
  const entries = request.anchors.flatMap((anchor): readonly FloatRegistryEntryPt[] => {
    if (anchor.kind === 'frame') {
      // WORD_TEXT_FRAME_PRECEDING_TEXT_PUSH: earlier text of the page wraps
      // around the frame's first-placement exclusion; the frame paragraph
      // keeps that position when it is reached.
      const { carry } = anchor;
      if (!state.frozenAnchorFrames) state.frozenAnchorFrames = new Map();
      state.frozenAnchorFrames.set(anchor.occurrenceId, Object.freeze({ ...carry.bounds }));
      return [
        Object.freeze({
          kind: 'frame' as const,
          occurrenceId: anchor.occurrenceId,
          exclusionId: anchor.occurrenceId,
          paragraphId: paragraphIdFor(anchor.paragraphSource),
          exclusionMode: carry.exclusionMode,
          ...(carry.avoidedByTablesAfter === undefined
            ? {} : { avoidedByTablesAfter: carry.avoidedByTablesAfter }),
          bounds: carry.bounds,
          exclusionBounds: carry.exclusionBounds,
        }),
      ];
    }
    if (anchor.kind === 'host-drawing') {
      // The anchor may already stand in an earlier column of the page.
      if (sessionState.floatRegistry.entries.some((entry) => entry.occurrenceId === anchor.occurrenceId)) return [];
      // WORD_LATER_ANCHOR_EARLIER_LINE_WRAP: register the first-placement
      // geometry at page start; the anchor paragraph keeps the same frame.
      const { carry } = anchor;
      if (!state.frozenAnchorFrames) state.frozenAnchorFrames = new Map();
      state.frozenAnchorFrames.set(anchor.occurrenceId, Object.freeze({ ...carry.bounds }));
      // `word-vertical-section-upright-block-table`: from that frame the
      // drawing lies below the upright tables in place, as its paragraph's
      // own acquisition places it (paragraph.ts).
      // Read only in such a section: a horizontal page places nothing here.
      const carrier = state.verticalPhys && uprightBlockPaginates(state.verticalPhys)
        ? sourceElement(dependencies.source, anchor.paragraphSource) : undefined;
      const behavior = carrier?.type !== 'paragraph' ? undefined : carrier.runs.flatMap((run) =>
        'anchorAcquisitionInput' in run && run.anchorAcquisitionInput?.occurrenceId === anchor.occurrenceId
          ? [run.anchorAcquisitionInput.behavior] : [])[0];
      const { move, pin } = !behavior ? { move: null } : placeAmongObstacles(anchor, {
        rect: carry.bounds,
        exclusionBounds: carry.exclusionBounds,
        horizontalOwnership: carry.horizontalOwnership ?? 'host',
        verticalOwnership: carry.verticalOwnership ?? 'host',
        wrapped: true,
        behavior,
      });
      const shifted = <Rect extends { xPt: number; yPt: number }>(rect: Rect): Rect =>
        !move || (move.xPt === 0 && move.yPt === 0) ? rect
          : Object.freeze({ ...rect, xPt: rect.xPt + move.xPt, yPt: rect.yPt + move.yPt });
      return [
        Object.freeze({
          kind: 'shape' as const,
          occurrenceId: anchor.occurrenceId,
          exclusionId: anchor.occurrenceId,
          paragraphId: paragraphIdFor(anchor.paragraphSource),
          bounds: pin ? pin.bounds : shifted(carry.bounds),
          exclusionBounds: pin ? pin.exclusionBounds : shifted(carry.exclusionBounds),
          ...(carry.horizontalOwnership ? { horizontalOwnership: carry.horizontalOwnership } : {}),
          ...(carry.verticalOwnership ? { verticalOwnership: carry.verticalOwnership } : {}),
          wrap: carry.wrap,
          wrapSide: carry.wrapSide ?? null,
          ...(carry.wrapDistances ? { wrapDistances: carry.wrapDistances } : {}),
          ...(pin?.wrapPolygon ? { wrapPolygon: pin.wrapPolygon }
            : carry.wrapPolygon && !pin ? { wrapPolygon: Object.freeze(carry.wrapPolygon.map(shifted)) } : {}),
          ...(carry.topEdgeInclusiveFromYPt === undefined
            ? {} : { topEdgeInclusiveFromYPt: carry.topEdgeInclusiveFromYPt }),
          ...(carry.anchorLineExemptTopPt === undefined
            ? {} : { anchorLineExemptTopPt: carry.anchorLineExemptTopPt }),
        }),
      ];
    }
    if (anchor.kind === 'floating-table') {
      // §17.4.57 topFromText is the minimum gap above a positioned
      // table. In controlled Word output, a page-positioned table
      // keeps its authored y while preceding paragraph lines that
      // intersect its exclusion move below it. This holds with and
      // without an intervening empty mark; increasing topFromText
      // can move even the first line. Reuse the first pass's actual
      // page/fragment bounds rather than guessing table height here.
      const table = sourceElement(dependencies.source, anchor.tableSource);
      if (table.type !== 'table') {
        throw new Error('Page-positioned table prescan source kind mismatch');
      }
      const positioning = state.acquisitionInputs.tableFormatInput(table).positioning;
      if (!positioning) throw new Error('Positioned table prescan lacks positioning');
      const overlap = table.overlap === 'never' ? ('never' as const) : ('overlap' as const);
      const paragraphId = paragraphIdFor(anchor.tableSource);
      // The first pass places the table before the page's header and footer
      // tables are measured, so tblOverlap (§17.4.56) is applied to them here.
      const { bounds } = resolveFloatPlacement({
        moving: {
          occurrenceId: anchor.occurrenceId, kind: 'table', tableOverlap: overlap, paragraphId,
          bounds: anchor.bounds, exclusionBounds: anchor.bounds,
        },
        blockers: sessionState.floatRegistry.entries
          .filter((entry) => pageStoryTableEntries.has(entry)).map(floatRegistryParticipant),
        avoidance: floatingTableAvoidance(),
        rightBoundaryPt: geometry.pageWidth,
        overlapEpsilonPt: FLOAT_OVERLAP_EPS,
        rightBoundarySlackPt: FLOAT_PAGE_RIGHT_SLACK,
        pageVerticalBoundsPt: { topPt: 0, bottomPt: geometry.pageHeight },
      });
      return [
        Object.freeze({
          kind: 'table' as const,
          occurrenceId: anchor.occurrenceId,
          overlap,
          paragraphId,
          bounds,
          exclusionBounds: Object.freeze({
            xPt: bounds.xPt - positioning.leftFromTextPt,
            yPt: bounds.yPt - positioning.topFromTextPt,
            widthPt: bounds.widthPt + positioning.leftFromTextPt + positioning.rightFromTextPt,
            heightPt: bounds.heightPt + positioning.topFromTextPt + positioning.bottomFromTextPt,
          }),
        }),
      ];
    }
    // A producer page object's drawing lives in its page story, not the body.
    const paragraph = isPageObjectSource(anchor.paragraphSource)
      ? nestedSourceElement(dependencies.source, anchor.paragraphSource)
      : sourceElement(dependencies.source, anchor.paragraphSource);
    if (paragraph.type !== 'paragraph') {
      throw new Error('Page-anchor prescan source kind mismatch');
    }
    const acquired = paragraph;
    const hostMatches = acquired.runs.filter(
      (run) => run.type === 'anchorHost' && run.anchorOccurrenceId === anchor.occurrenceId,
    );
    const payloads = acquired.runs
      .map((run, runIndex) => ({ run, runIndex }))
      .filter(
        (
          candidate,
        ): candidate is typeof candidate & {
          run: Extract<
            typeof candidate.run,
            {
              type: 'image' | 'chart' | 'shape' | 'unavailableDrawing';
            }
          > & {
            anchorAcquisitionInput: NonNullable<
              Extract<
                typeof candidate.run,
                {
                  type: 'image' | 'chart' | 'shape' | 'unavailableDrawing';
                }
              >['anchorAcquisitionInput']
            >;
          };
        } =>
          (candidate.run.type === 'image' ||
            candidate.run.type === 'chart' ||
            candidate.run.type === 'shape' ||
            candidate.run.type === 'unavailableDrawing') &&
          candidate.run.anchorAcquisitionInput?.occurrenceId === anchor.occurrenceId,
      )
      .sort(
        (left, right) =>
          (left.run.anchorAcquisitionInput.group?.sourceIndex ?? 0) -
            (right.run.anchorAcquisitionInput.group?.sourceIndex ?? 0) ||
          left.runIndex - right.runIndex,
      );
    if (hostMatches.length !== 1 || payloads.length === 0) {
      const publicRun = paragraph.runs.find(
        (run, runIndex) =>
          publicAnchorBridge(anchor.paragraphSource, runIndex)?.occurrenceId ===
          anchor.occurrenceId,
      );
      if (publicRun) {
        if (
          (publicRun.type === 'image' ||
            publicRun.type === 'chart' ||
            publicRun.type === 'shape') &&
          (publicRun.wrapMode === 'none'
            || (isVerticalTextDirection(request.location.section.textDirection)
              && isBlockAxisHostReference(publicRun.anchorXRelativeFrom)))
        )
          return [];
        const candidate: BodyAcquisitionState = {
          ...state,
          floats: [...state.floats],
          pageAnchorPrescanned: new Set(state.pageAnchorPrescanned),
        };
        applyBodyAcquisitionLocationTo(services, candidate, request.location);
        const publicEntries = acquirePublicParagraphFloats(
          sessionState,
          publicAnchorBridge,
          paragraph,
          anchor.paragraphSource,
          candidate,
          new Set([anchor.occurrenceId]),
          paragraphIdFor(anchor.paragraphSource),
        );
        if (publicEntries.length !== 1) {
          throw new Error(`Public page-anchor prescan occurrence mismatch: ${anchor.occurrenceId}`);
        }
        publicParagraphs.add(paragraph);
        return publicEntries;
      }
      // A drawing of the public model without a wrap has no bridge
      // (publicAnchorBridge) and excludes nothing: a VML shape that states only
      // one of its two reference frames.
      if (/^public-(?:shape|anchor):/.test(anchor.occurrenceId)) return [];
      throw new Error(
        `Page-anchor prescan occurrence acquisition mismatch: ${anchor.occurrenceId}`,
      );
    }
    // ECMA-376 §17.6.20 + §§20.4.2.3/.7/.10/.11: positionH/V and
    // extent resolve in the upright physical drawing frame, against the
    // physical page and margins (`uprightPhysicalPageFrames`). The page
    // registry is section-logical, so page-start prescan must apply the
    // section writing mode's canonical physical-to-logical affine
    // inverse before the exclusion can affect earlier body content.
    // The anchor paragraph's own acquisition registers such an exclusion.
    if (isVerticalTextDirection(request.location.section.textDirection)
      && isBlockAxisHostReference(payloads[0]!.run.anchorAcquisitionInput.horizontal.relativeFrom)) {
      return [];
    }
    const verticalSpace = isVerticalTextDirection(request.location.section.textDirection)
      ? createSectionRegionCoordinateSpace(
          sectionWritingMode(request.location.section),
          uprightPhysicalExtent(
            { widthPt: frames.page.widthPt, heightPt: frames.page.heightPt },
            sectionWritingMode(request.location.section),
          ),
        )
      : undefined;
    const uprightFrames = verticalSpace
      ? uprightPhysicalPageFrames(frames, sectionWritingMode(request.location.section))
      : request.location.anchorMargins ? withSideMargins(frames, request.location.anchorMargins) : frames;
    // word-page-anchor-region-registration: the width counts from the margins
    // of the anchor's section.
    const authored = resolveAnchorFrame({
      acquisition: payloads[0]!.run.anchorAcquisitionInput,
      frames: uprightFrames,
      ...(verticalSpace ? {}
        : { sizeFrames: anchor.sectionMargins ? withSideMargins(frames, anchor.sectionMargins) : frames }),
    });
    // An anchor without a position or a wrap kind has no place: its paragraph
    // leaves the drawing out and says why.
    if (authored.status !== 'resolved') return [];
    const authoredFrame = authored.geometry.objectFrame;
    const result = wordWrappingFloatsStayOnPage(state.layoutSettings.compat, verticalSpace !== undefined)
      ? resizeResolvedAnchorGeometry(authored, {
          ...authoredFrame,
          yPt: authoredFrame.yPt - wordWrappingFloatPageRisePt(authored.geometry, uprightFrames.page),
        })
      : authored;
    const retainedResult = verticalSpace
      ? projectPhysicalAnchorResult(result, verticalSpace.physicalToLogical)
      : result;
    const resolvedWrapBounds = retainedResult.geometry.wrapBounds;
    const wrapped = resolvedWrapBounds !== null && retainedResult.geometry.wrap.kind !== 'none';
    const { move, pin } = verticalSpace === undefined ? { move: null } : placeAmongObstacles(anchor, {
      rect: retainedResult.geometry.objectFrame,
      exclusionBounds: resolvedWrapBounds ?? retainedResult.geometry.objectFrame,
      horizontalOwnership: anchorAxisOwnership(retainedResult, 'horizontal'),
      verticalOwnership: anchorAxisOwnership(retainedResult, 'vertical'),
      wrapped,
      behavior: payloads[0]!.run.anchorAcquisitionInput.behavior,
    });
    if (resolvedWrapBounds === null || !wrapped) {
      return [];
    }
    const shifted = <Rect extends { xPt: number; yPt: number }>(rect: Rect): Rect =>
      !move || (move.xPt === 0 && move.yPt === 0) ? rect
        : Object.freeze({ ...rect, xPt: rect.xPt + move.xPt, yPt: rect.yPt + move.yPt });
    const wrapBounds = pin ? pin.exclusionBounds : shifted(resolvedWrapBounds);
    const polygon =
      (pin ? pin.wrapPolygon : retainedResult.geometry.wrap.polygon?.points.map(shifted)) ??
      Object.freeze([
        Object.freeze({ xPt: wrapBounds.xPt, yPt: wrapBounds.yPt }),
        Object.freeze({ xPt: wrapBounds.xPt + wrapBounds.widthPt, yPt: wrapBounds.yPt }),
        Object.freeze({
          xPt: wrapBounds.xPt + wrapBounds.widthPt,
          yPt: wrapBounds.yPt + wrapBounds.heightPt,
        }),
        Object.freeze({ xPt: wrapBounds.xPt, yPt: wrapBounds.yPt + wrapBounds.heightPt }),
      ]);
    return [
      Object.freeze({
        kind: 'shape' as const,
        occurrenceId: anchor.occurrenceId,
        paragraphId: paragraphIdFor(anchor.paragraphSource),
        bounds: pin ? pin.bounds : shifted(retainedResult.geometry.objectFrame),
        exclusionBounds: wrapBounds,
        wrap: retainedResult.geometry.wrap.kind,
        wrapSide: retainedResult.geometry.wrap.side,
        wrapDistances: retainedResult.geometry.wrap.distances,
        wrapPolygon: Object.freeze([...polygon]),
      }),
    ];
  });
  publicParagraphs.forEach((paragraph) => state.pageAnchorPrescanned?.add(paragraph));
  // What each drawing is registered with, by occurrence, for its paragraph
  // to compare with what it acquires (registeredDrawingPins).
  if (state.verticalPhys && uprightBlockPaginates(state.verticalPhys)) {
    const registered = state.registeredDrawings ?? (state.registeredDrawings = new Map());
    for (let at = 0; at < entries.length; at += 1) {
      const entry = entries[at]!;
      if (entry.kind === 'shape') registered.set(entry.occurrenceId, entry);
    }
  }
  if (entries.length === 0) return null;
  return Object.freeze({
    floats: Object.freeze({
      coordinateSpace: 'logical-page-points' as const,
      // Page-owned wrap exclusions survive same-page column/section
      // cutovers, so their transaction identity belongs to the physical
      // page rather than the active body flow domain.
      flowDomainId: sessionState.floatRegistry.flowDomainId,
      baseEntries: sessionState.floatRegistry.entries,
      baseNextParagraphId: sessionState.floatRegistry.nextParagraphId,
      nextParagraphId: sessionState.floatRegistry.nextParagraphId + entries.length,
      entries: Object.freeze(entries),
    }),
  });
}

function measureBodyLineNumberGlyph(
  context: BodySessionDependencies,
  text: Parameters<NonNullable<BodyLayoutSession['measureLineNumberGlyph']>>[0],
): ReturnType<NonNullable<BodyLayoutSession['measureLineNumberGlyph']>> {
  const {
    source,
    measureContext,
  } = context;
  const previousFont = measureContext.font;
  try {
    const fontSizePt = source.fonts.defaultBodyFontSizePt;
    const font = buildFont(false, false, fontSizePt, null, {});
    measureContext.font = font;
    const metrics = measureContext.measureText(text);
    return Object.freeze({
      widthPt: metrics.width,
      ascentPt:
        metrics.fontBoundingBoxAscent ?? metrics.actualBoundingBoxAscent ?? fontSizePt * 0.8,
      descentPt:
        metrics.fontBoundingBoxDescent ?? metrics.actualBoundingBoxDescent ?? fontSizePt * 0.2,
      font,
    });
  } finally {
    measureContext.font = previousFont;
  }
}

function resetBodyPageAcquisition(
  context: BodySessionDependencies,
  next: Parameters<NonNullable<BodyLayoutSession['resetPageAcquisition']>>[0],
): ReturnType<NonNullable<BodyLayoutSession['resetPageAcquisition']>> {
  const {
    services,
    state,
    sessionState,
    pageRegistryFlowDomainId,
  } = context;
  state.floats = [];
  state.floatParaSeq = 0;
  state.pageAnchorPrescanned = new Set();
  state.frozenAnchorFrames = new Map();
  // `word-vertical-section-upright-block-table`: the page state of upright
  // block tables is made by the first use on the page, so a page without
  // them allocates none.
  state.pinnedAnchorFrames = undefined;
  state.registeredDrawings = undefined;
  state.uprightBlockIndex = undefined;
  sessionState.floatRegistry = Object.freeze({
    coordinateSpace: 'logical-page-points' as const,
    flowDomainId: pageRegistryFlowDomainId(next.pageIndex),
    entries: Object.freeze([]),
    nextParagraphId: 0,
  });
  sessionState.drawingCollisionRegistry = createDrawingMLCollisionRegistry(
    pageRegistryFlowDomainId(next.pageIndex),
    'logical-page-points',
  );
  setBodyAcquisitionLocation(services, state, sessionState, next);
}

/** The registry entries of header and footer tables. */
const pageStoryTableEntries = new WeakSet<FloatRegistryEntryPt>();

/** WORD_HEADER_FOOTER_POSITIONED_TABLE: the body keeps clear of the page's
 * header and footer tables as it does of its own positioned tables. */
function registerBodyPageStoryTables(
  context: BodySessionDependencies,
  tables: readonly PageStoryTableExclusion[],
  drawings: readonly PageStoryDrawingExclusion[] = [],
): void {
  const { sessionState } = context;
  const firstParagraphId = sessionState.floatRegistry.nextParagraphId;
  const { headerFooterTextWrapsTables } = context.state.layoutSettings.compat;
  const tableEntries = tables.map(({ id, bounds, exclusionBounds, overlap }, index): FloatRegistryEntryPt => Object.freeze({
    kind: 'table', occurrenceId: id, exclusionId: id, paragraphId: firstParagraphId + index,
    bounds, exclusionBounds,
    // WORD_BODY_TABLE_AT_STORY_TABLE: before mode 15 only the body table's
    // own tblOverlap="never" keeps the two apart.
    overlap: headerFooterTextWrapsTables ? overlap : 'overlap',
  }));
  for (const entry of tableEntries) pageStoryTableEntries.add(entry);
  const entries = [...tableEntries, ...drawings.map((drawing, index): FloatRegistryEntryPt => Object.freeze({
    ...drawing, paragraphId: firstParagraphId + tables.length + index,
  }))];
  const { coordinateSpace, flowDomainId, entries: baseEntries } = sessionState.floatRegistry;
  commitBodyFlowRegistryDelta(context, {
    floats: {
      coordinateSpace, flowDomainId, baseEntries, baseNextParagraphId: firstParagraphId,
      nextParagraphId: firstParagraphId + entries.length, entries: Object.freeze(entries),
    },
  });
}

function captureBodyPageAcquisition(context: BodySessionDependencies): () => void {
  const { state, sessionState } = context;
  const { floatRegistry, drawingCollisionRegistry } = sessionState;
  const { floatParaSeq } = state;
  const floats = [...state.floats];
  const prescanned = new Set(state.pageAnchorPrescanned);
  return () => {
    state.floats = [...floats];
    state.floatParaSeq = floatParaSeq;
    state.pageAnchorPrescanned = new Set(prescanned);
    sessionState.floatRegistry = floatRegistry;
    sessionState.drawingCollisionRegistry = drawingCollisionRegistry;
  };
}

function bodyFlowRegistrySnapshot(
  context: BodySessionDependencies,
): ReturnType<NonNullable<BodyLayoutSession['flowRegistrySnapshot']>> {
  const {
    sessionState,
  } = context;
  return Object.freeze({
    floats: sessionState.floatRegistry,
    drawingCollisions: sessionState.drawingCollisionRegistry,
  });
}

/** The float a paragraph wraps around, of a registry entry. */
function registeredFloatRect(entry: FloatRegistryEntryPt): FloatRect {
  const left = entry.wrapDistances?.leftPt ?? entry.bounds.xPt - entry.exclusionBounds.xPt;
  const top = entry.wrapDistances?.topPt ?? entry.bounds.yPt - entry.exclusionBounds.yPt;
  const right =
    entry.wrapDistances?.rightPt ??
    entry.exclusionBounds.xPt +
      entry.exclusionBounds.widthPt -
      entry.bounds.xPt -
      entry.bounds.widthPt;
  const bottom =
    entry.wrapDistances?.bottomPt ??
    entry.exclusionBounds.yPt +
      entry.exclusionBounds.heightPt -
      entry.bounds.yPt -
      entry.bounds.heightPt;
  const core = {
    mode: (entry.kind === 'frame' && entry.exclusionMode
      ? entry.exclusionMode
      : entry.wrap === 'topAndBottom' ? 'topAndBottom' : 'square') as FloatRect['mode'],
    ...(entry.kind === 'shape'
      ? {
          anchorOccurrenceId: entry.occurrenceId,
          acquisitionOccurrenceId: entry.occurrenceId,
        }
      : {}),
    ...(entry.wrap
      ? {
          authoredWrap: entry.wrap,
          wrapPolygon: entry.wrapPolygon,
        }
      : {}),
    imageKey:
      entry.exclusionId ?? (entry.kind === 'table' ? `body:float:${entry.paragraphId}` : ''),
    imageX: entry.bounds.xPt,
    imageY: entry.bounds.yPt,
    imageW: entry.bounds.widthPt,
    imageH: entry.bounds.heightPt,
    xLeft: entry.exclusionBounds.xPt,
    xRight: entry.exclusionBounds.xPt + entry.exclusionBounds.widthPt,
    yTop: entry.exclusionBounds.yPt,
    yBottom: entry.exclusionBounds.yPt + entry.exclusionBounds.heightPt,
    side: entry.wrapSide ?? 'bothSides',
    distLeft: left,
    distRight: right,
    distTop: top,
    distBottom: bottom,
    paraId: entry.paragraphId,
    ...(entry.topEdgeInclusiveFromYPt === undefined
      ? {} : { topEdgeInclusiveFromYPt: entry.topEdgeInclusiveFromYPt }),
    ...(entry.anchorLineExemptTopPt === undefined
      ? {} : { exemptLineTopPt: entry.anchorLineExemptTopPt }),
  };
  return entry.kind === 'table'
    ? {
        ...core,
        kind: 'table',
        tableOverlap: entry.overlap,
      }
    : { ...core, kind: entry.kind, ...(entry.kind === 'frame' && entry.dropCap ? { dropCap: true as const } : {}) };
}

function commitBodyFlowRegistryDelta(
  context: BodySessionDependencies,
  delta: Parameters<NonNullable<BodyLayoutSession['commitFlowRegistryDelta']>>[0],
): ReturnType<NonNullable<BodyLayoutSession['commitFlowRegistryDelta']>> {
  const {
    state,
    sessionState,
  } = context;
  if (!delta.floats && !delta.drawingCollisions) {
    throw new Error('Body flow registry delta must update at least one registry');
  }
  if (delta.floats) {
    validateFloatingTableRegistryDelta(delta.floats, {
      coordinateSpace: sessionState.floatRegistry.coordinateSpace,
      flowDomainId: sessionState.floatRegistry.flowDomainId,
      entries: sessionState.floatRegistry.entries,
      nextParagraphId: sessionState.floatRegistry.nextParagraphId,
    });
  }
  if (delta.drawingCollisions) {
    validateDrawingMLCollisionRegistryDelta(
      sessionState.drawingCollisionRegistry,
      delta.drawingCollisions,
    );
  }
  const nextDrawingCollisionRegistry = delta.drawingCollisions
    ? applyDrawingMLCollisionRegistryDelta(
        sessionState.drawingCollisionRegistry,
        delta.drawingCollisions,
      )
    : sessionState.drawingCollisionRegistry;
  if (delta.floats) {
    state.floats.push(...delta.floats.entries.map(registeredFloatRect));
    sessionState.floatRegistry = Object.freeze({
      ...sessionState.floatRegistry,
      entries: Object.freeze([...sessionState.floatRegistry.entries, ...delta.floats.entries]),
      nextParagraphId: delta.floats.nextParagraphId,
    });
    state.floatParaSeq = delta.floats.nextParagraphId;
  }
  sessionState.drawingCollisionRegistry = nextDrawingCollisionRegistry;
}

/** The wrap rectangle of an upright block's text exclusion
 * (`word-vertical-section-upright-block-table`): a square exclusion that a
 * line strip ending exactly at its block start meets too. `ordinal` numbers
 * the page's upright exclusions; it gives each its own float paragraph id, so
 * the same-paragraph overlap rule never pairs it with another float. */
function uprightBlockExclusionFloat(
  exclusion: UprightBlockExclusion,
  ordinal: number,
  leastBoundedGapPt: number,
): FloatRect {
  const { xPt, yPt, widthPt, heightPt } = exclusion.bounds;
  return {
    kind: 'frame',
    mode: 'square',
    imageKey: exclusion.id,
    imageX: xPt,
    imageY: yPt,
    imageW: widthPt,
    imageH: heightPt,
    xLeft: xPt,
    xRight: xPt + widthPt,
    yTop: yPt,
    yBottom: yPt + heightPt,
    side: 'bothSides',
    distLeft: 0,
    distRight: 0,
    distTop: 0,
    distBottom: 0,
    paraId: -1 - ordinal,
    bandStartInclusive: true,
    leastBoundedGapPt,
  };
}

/** By layout services, which every pass of one layout execution shares and
 * whose acquisition cache the versions key. */
const uprightTableBoxVersionsByServices = new WeakMap<object, UprightTableBoxVersions>();

/**
 * BodyLayoutSession.commitUprightBlocks. Upright blocks are kept beside the
 * float registry, not in it: a registration appends one box to the page's
 * upright block index, its slots, its text exclusions and its entry in the
 * history of placed tables, each in constant time however many blocks the
 * page already holds. Every line laid out afterwards wraps around them
 * (addUprightBlockExclusionFloats), and a wrapped drawing anchored after a
 * table does not cover it (uprightDrawingMovePt). Positioned tables
 * read the float registry and do not avoid upright block tables.
 */
function commitBodyUprightBlocks(
  context: BodySessionDependencies,
  registration: UprightBlockRegistration,
): void {
  const { state } = context;
  const index = state.uprightBlockIndex ?? (state.uprightBlockIndex = emptyUprightBlockPageIndex());
  if (registration.box) {
    if (registration.boxOrder === undefined) throw new Error('An upright block box requires its body order');
    addUprightBlockBox(index, registration.box, WORD_UPRIGHT_TABLE_TABLE_CLEARANCE_PT, registration.boxOrder);
  }
  for (const slot of registration.slots) index.slots.set(slot.sourceIndex, slot);
  if (registration.segmentPin) index.segmentPins.set(registration.segmentPin.key, registration.segmentPin.bounds);
  for (const exclusion of registration.exclusions) addUprightBlockExclusion(index, exclusion);
  if (registration.tail) {
    index.tail = registration.tail;
  }
  const tableBox = uprightRegistrationTableBox(registration);
  if (tableBox) {
    let versions = uprightTableBoxVersionsByServices.get(context.services);
    if (!versions) uprightTableBoxVersionsByServices.set(context.services, versions = new Map());
    addUprightTableBox(index, tableBox.sourceIndex, tableBox.box, versions);
    moveUprightPageDrawingsBelowTableBox(index, tableBox, uprightDrawingLimits(state));
  }
}

/**
 * Adds to `candidate.floats`, the wrap rectangles one paragraph is laid out
 * against, the upright block exclusions its lines can meet from `location`
 * on (uprightBlockExclusionsAhead), and those of `planned` blocks
 * (`word-vertical-section-upright-table-rewrapped-strip`: the upright blocks
 * planned after a fragment exclude its text as registered ones do). The
 * page's exclusions are not part of `state.floats`, so a paragraph neither
 * copies nor scans the exclusions of blocks it cannot reach.
 *
 * The inline band searched is the column's, widened on both sides by the
 * paragraph's largest negative indent (§17.3.1.12: start, first line or
 * hanging, end): such a line leaves the column band and can reach a block of
 * the neighbouring column. The indents are the resolved ones the paragraph
 * is laid out with (resolveBodyParagraphLayoutContext), so those of its
 * style and of its numbering level (§17.9.6) count like its own.
 */
/** `word-vertical-section-upright-block-table`: a strip that meets a table
 * has no text in less than the least room (with and without a line grid)
 * between the table and what bounds that room along the strip: the
 * column's end or a wrapped object below the table, the column's start or
 * a wrapped object above a table stacked below another. */
function uprightLeastRoomPt(context: Readonly<{ lineGrid: Readonly<{ active: boolean }> }>): number {
  return context.lineGrid.active
    ? WORD_UPRIGHT_TABLE_LEAST_ROOM_BELOW_PT : WORD_UPRIGHT_TABLE_LEAST_ROOM_BELOW_NO_GRID_PT;
}

/** How far a paragraph's lines can leave its column band on either side:
 * its largest negative indent (§17.3.1.12: start, first line or hanging,
 * end), as resolved for layout. */
function paragraphOutdentPt(context: Readonly<{
  physicalIndentLeftPt: number; physicalIndentRightPt: number; firstIndentPt: number;
}>): number {
  const startPt = context.physicalIndentLeftPt;
  return Math.max(0, -startPt, -(startPt + context.firstIndentPt), -context.physicalIndentRightPt);
}

/**
 * `word-vertical-section-upright-block-table`: the wrap rectangles of the
 * page's upright block exclusions (StoryLayoutAcquisitionInput
 * .uprightExclusions, in story coordinates) that a story paragraph laid out
 * from `fromBlockPt` in the band [`bandStartPt`, `bandEndPt`] can meet, by
 * the same reach as a body paragraph's (uprightBlockExclusionsAhead, the
 * band widened by the paragraph's outdent) and with the same least room.
 */
function storyUprightExclusionFloats(
  entries: readonly UprightBlockExclusionEntry[] | undefined,
  context: Parameters<typeof uprightLeastRoomPt>[0] & Parameters<typeof paragraphOutdentPt>[0],
  fromBlockPt: number,
  bandStartPt: number,
  bandEndPt: number,
): readonly FloatRect[] {
  if (!entries || entries.length === 0) return [];
  const outdentPt = paragraphOutdentPt(context);
  const leastRoomPt = uprightLeastRoomPt(context);
  return entries.flatMap(({ exclusion, ordinal }) => {
    const { bounds } = exclusion;
    return bounds.yPt + bounds.heightPt > fromBlockPt
      && bounds.xPt <= bandEndPt + outdentPt && bounds.xPt + bounds.widthPt >= bandStartPt - outdentPt
      ? [uprightBlockExclusionFloat(exclusion, ordinal, leastRoomPt)] : [];
  });
}

function addUprightBlockExclusionFloats(
  candidate: BodyAcquisitionState,
  location: BodyAcquisitionLocation,
  paragraph: ParagraphLayoutSource,
  planned?: UprightBlockRegistration,
): void {
  const index = candidate.uprightBlockIndex;
  const fromIndex = index !== undefined && index.exclusionCount > 0;
  if (!fromIndex && !planned?.exclusions.length) return;
  const band = location.availableBounds;
  const bandEndPt = band.xPt + band.widthPt;
  const context = resolveBodyParagraphLayoutContext(candidate, paragraph);
  const leastRoomPt = uprightLeastRoomPt(context);
  const float = (exclusion: UprightBlockExclusion, ordinal: number): FloatRect =>
    uprightBlockExclusionFloat(exclusion, ordinal, leastRoomPt);
  if (fromIndex) {
    const outdentPt = paragraphOutdentPt(context);
    for (const entry of uprightBlockExclusionsAhead(
      index, location.cursorPt.yPt, band.xPt - outdentPt, bandEndPt + outdentPt,
    )) candidate.floats.push(float(entry.exclusion, entry.ordinal));
  }
  const ordinal = index?.exclusionCount ?? 0;
  planned?.exclusions.forEach((exclusion, at) => {
    candidate.floats.push(float(exclusion, ordinal + at));
  });
}

function acquirePublicParagraphFloats(
  sessionState: BodySessionDependencies['sessionState'],
  publicAnchorBridge: ConcreteBodyKernelContext['publicAnchorBridge'],
  paragraph: LayoutParagraphBlock,
  source: SourceRef,
  candidate: BodyAcquisitionState,
  onlyOccurrenceIds?: ReadonlySet<string>,
  paragraphId = sessionState.floatRegistry.nextParagraphId,
): readonly FloatRegistryEntryPt[] {
  // Read for the first bridged run only: a paragraph without one does not
  // read the page's registry.
  let committedOccurrenceIds: Set<string> | undefined;
  const committed = (occurrenceId: string): boolean => (committedOccurrenceIds ??= new Set(
    sessionState.floatRegistry.entries.map((entry) => entry.occurrenceId),
  )).has(occurrenceId);
  const publicRuns = paragraph.runs.flatMap((run, runIndex) => {
    if (run.type !== 'shape' && run.type !== 'image' && run.type !== 'chart') return [];
    const bridge = publicAnchorBridge(source, runIndex);
    if (
      !bridge ||
      (onlyOccurrenceIds && !onlyOccurrenceIds.has(bridge.occurrenceId)) ||
      committed(bridge.occurrenceId) ||
      (bridge.pageOwned && candidate.pageAnchorPrescanned?.has(paragraph))
    )
      return [];
    return [
      {
        run,
        occurrenceId: bridge.occurrenceId,
      },
    ];
  });
  if (publicRuns.length === 0) return Object.freeze([]);
  const baseFloatCount = candidate.floats.length;
  registerAnchorFloats(
    { ...paragraph, runs: publicRuns.map(({ run }) => run) },
    candidate,
    candidate.y,
  );
  const registered = candidate.floats.slice(baseFloatCount);
  if (registered.length !== publicRuns.length) {
    throw new Error('Public paragraph anchor acquisition did not retain every wrap float');
  }
  return Object.freeze(
    registered.map((float, index): FloatRegistryEntryPt => {
      const occurrenceId = publicRuns[index]!.occurrenceId;
      return Object.freeze({
        kind: 'shape',
        occurrenceId,
        exclusionId: occurrenceId,
        paragraphId,
        bounds: Object.freeze({
          xPt: float.imageX,
          yPt: float.imageY,
          widthPt: float.imageW,
          heightPt: float.imageH,
        }),
        exclusionBounds: Object.freeze({
          xPt: float.xLeft,
          yPt: float.yTop,
          widthPt: float.xRight - float.xLeft,
          heightPt: float.yBottom - float.yTop,
        }),
        wrap: publicRuns[index]!.run.wrapMode as NonNullable<FloatRegistryEntryPt['wrap']>,
        wrapSide: float.side,
        wrapDistances: Object.freeze({
          topPt: float.distTop,
          rightPt: float.distRight,
          bottomPt: float.distBottom,
          leftPt: float.distLeft,
        }),
        ...(float.wrapPolygon ? { wrapPolygon: Object.freeze([...float.wrapPolygon]) } : {}),
      });
    }),
  );
}

/** The wrapped drawings of `layout` that were registered when the page
 * started (`registered`, by occurrence), with the frame, text exclusion and
 * wrap polygon the acquisition gave them, and whether the registered frame
 * or exclusion differs from those (AcquiredParagraphBlock.uprightDrawingPins).
 * Only the paragraph's own drawings are looked up. */
function registeredDrawingPins(
  registered: ReadonlyMap<string, Readonly<{ bounds: LayoutRect; exclusionBounds: LayoutRect }>>,
  layout: ParagraphLayout,
  collisions: readonly DrawingMLCollisionEntryPt[],
): ReadonlyArray<Readonly<{ occurrenceId: string; pin: UprightDrawingPin; differs: boolean }>> {
  const differ = (first: LayoutRect, second: LayoutRect) =>
    Math.abs(first.xPt - second.xPt) > 1e-6 || Math.abs(first.yPt - second.yPt) > 1e-6
    || Math.abs(first.widthPt - second.widthPt) > 1e-6 || Math.abs(first.heightPt - second.heightPt) > 1e-6;
  let frames: Map<string, Extract<NonNullable<ParagraphLayout['anchorFrames']>[number], { status: 'resolved' }>> | null = null;
  const pins: Array<Readonly<{ occurrenceId: string; pin: UprightDrawingPin; differs: boolean }>> = [];
  for (let at = 0; at < collisions.length; at += 1) {
    const collision = collisions[at]!;
    const entry = registered.get(collision.occurrenceId);
    if (!entry) continue;
    if (!frames) {
      frames = new Map();
      for (const frame of layout.anchorFrames ?? []) {
        if (frame.status === 'resolved') frames.set(frame.occurrenceId, frame);
      }
    }
    const frame = frames.get(collision.occurrenceId);
    if (!frame || !frame.geometry.wrapBounds || frame.geometry.wrap.kind === 'none') continue;
    const exclusionBounds = frame.geometry.wrapBounds;
    pins.push(Object.freeze({
      occurrenceId: collision.occurrenceId,
      pin: Object.freeze({
        bounds: collision.bounds,
        exclusionBounds,
        ...(frame.geometry.wrap.polygon ? { wrapPolygon: frame.geometry.wrap.polygon.points } : {}),
      }),
      differs: differ(entry.bounds, collision.bounds) || differ(entry.exclusionBounds, exclusionBounds),
    }));
  }
  return pins;
}

function retainedBodyParagraphFloatEntries(
  sessionState: BodySessionDependencies['sessionState'],
  layout: ParagraphLayout,
  /** WORD_HOST_FLOAT_BOTTOM_MARGIN_DEFERRAL: acquired without text wrap. */
  deferredOccurrenceIds: readonly string[] = [],
): readonly FloatRegistryEntryPt[] {
  const hostFrames = new Map(
    (layout.anchorFrames ?? []).flatMap((frame) => {
      if (frame.status !== 'resolved') return [];
      const isHostAxis = (axis: typeof frame.axes.horizontal) =>
        axis.status === 'resolved' &&
        (axis.referenceFrame === 'paragraph' ||
          axis.referenceFrame === 'line' ||
          axis.referenceFrame === 'character');
      return isHostAxis(frame.axes.horizontal) || isHostAxis(frame.axes.vertical)
        ? [[frame.occurrenceId, frame] as const]
        : [];
    }),
  );
  if (hostFrames.size === 0) return Object.freeze([]);
  // A drawing carried to this page (WORD_LATER_ANCHOR_EARLIER_LINE_WRAP) is
  // already registered with the same geometry.
  const registered = new Set(sessionState.floatRegistry.entries.map((entry) => entry.occurrenceId));
  const exclusions = new Map(
    layout.exclusions.flatMap((exclusion) =>
      exclusion.anchorOccurrenceId ? [[exclusion.anchorOccurrenceId, exclusion] as const] : [],
    ),
  );
  return Object.freeze(
    (layout.anchorCollisions ?? []).flatMap((collision): FloatRegistryEntryPt[] => {
      const frame = hostFrames.get(collision.occurrenceId);
      if (!frame || registered.has(collision.occurrenceId)) return [];
      if (frame.geometry.wrap.kind === 'none') return [];
      const exclusion = exclusions.get(collision.occurrenceId);
      if (!exclusion) {
        if (deferredOccurrenceIds.includes(collision.occurrenceId)) return [];
        throw new Error(`Wrapped anchor omitted exclusion geometry: ${collision.occurrenceId}`);
      }
      return [
        Object.freeze({
          kind: 'shape' as const,
          occurrenceId: collision.occurrenceId,
          exclusionId: collision.occurrenceId,
          paragraphId: sessionState.floatRegistry.nextParagraphId,
          bounds: collision.bounds,
          exclusionBounds: exclusion.bounds,
          horizontalOwnership: collision.horizontalOwnership,
          verticalOwnership: collision.verticalOwnership,
          wrap: frame.geometry.wrap.kind,
          wrapSide: frame.geometry.wrap.side,
          wrapDistances: frame.geometry.wrap.distances,
          ...(frame.geometry.wrap.polygon
            ? { wrapPolygon: frame.geometry.wrap.polygon.points }
            : {}),
        }),
      ];
    }),
  );
}

/** The number of another page that the PAGE fields of a copy or a part of
 * their content show: the page a repeated header row was first placed on
 * (WORD_REPEATED_HEADER_ROW_FIELD_COPY), or that of a note's reference. */
function fieldPageNumber(
  state: BodyAcquisitionState,
  fieldPageIndex: number | undefined,
): Pick<BodyAcquisitionState, 'displayPageNumber' | 'pageNumberFormat'> | undefined {
  if (fieldPageIndex === undefined) return undefined;
  const page = state.layoutServices
    ? fieldAcquisitionContextOf(state.layoutServices).resolveDestinationPage?.(fieldPageIndex) : undefined;
  return {
    // Before page numbering is known (the first pagination pass) the
    // physical index stands in, as it does for every page.
    displayPageNumber: page?.displayPageNumber ?? fieldPageIndex + 1,
    pageNumberFormat: page?.pageNumberFormat ?? state.pageNumberFormat,
  };
}

function reacquireBodyTableBlock(
  state: BodyAcquisitionState,
  sourceStore: LayoutSourceStore,
  request: PageDependentTableBlockRequest,
): ParagraphLayout | TableLayout {
  if (request.acquired.kind !== 'paragraph') return request.acquired;
  const source = nestedSourceElement(sourceStore, request.acquired.source);
  if (source.type !== 'paragraph') {
    throw new Error('Table paragraph re-acquisition source kind mismatch');
  }
  const referenceDelta = request.paragraphAnchorReferenceDeltaPt !== undefined
    && wordGridFrameCarrierSourceOwnsNoFlow(
      state.acquisitionInputs.paragraphAcquisitionInput(source, request.acquired.source),
    )
    ? request.paragraphAnchorReferenceDeltaPt : undefined;
  const candidate: BodyAcquisitionState = {
    ...withTableCellStory(
      tableCellOwnerState(state),
      sourceCellChainFlowsHorizontally(sourceStore, request.acquired.source),
      request.verticalCellMode,
    ),
    anchorCellMinimumHeightPt: request.anchorCellContentHeightPt === undefined ? 0 : request.anchorCellContentHeightPt,
    anchorCellSplitRow: request.splitRowFragment === true,
    anchorCellExactRow: request.verticalCellExactRow === true,
    contentX: 0,
    contentW: request.acquired.flowBounds.widthPt,
    y: request.acquired.flowBounds.yPt,
    floats: (request.floatingTableExclusions ?? []).map(
      (bounds, index): FloatRect => ({
        kind: 'table',
        tableOverlap: 'never',
        mode: 'square',
        imageKey: `${TRANSIENT_TABLE_FINAL_FRAME_EXCLUSION_PREFIX}${index}`,
        imageX: bounds.xPt,
        imageY: bounds.yPt,
        imageW: bounds.widthPt,
        imageH: bounds.heightPt,
        xLeft: bounds.xPt,
        xRight: bounds.xPt + bounds.widthPt,
        yTop: bounds.yPt,
        yBottom: bounds.yPt + bounds.heightPt,
        side: 'bothSides',
        distLeft: 0,
        distRight: 0,
        distTop: 0,
        distBottom: 0,
        paraId: index,
      }),
    ),
    floatParaSeq: request.floatingTableExclusions?.length ?? 0,
    pageAnchorPrescanned: new Set<ParagraphLayoutSource>(),
    cellHostFlowPageTranslationPt: request.hostFlowPageTranslationPt,
    cellParagraphAnchorReferenceDeltaPt: referenceDelta,
    ...fieldPageNumber(state, request.fieldPageIndex),
  };
  const { cut } = request;
  // The rest of a cut paragraph opens its page or column: the floats of the
  // blocks above it stay on an earlier one, and it does not wrap around them.
  const inheritedAuthority = cut ? undefined : inheritedParagraphAuthorityForReacquisition(request.acquired);
  const tableAcquisition = state.retainedTableAcquisition;
  const boundary = cut && cellParagraphAcquisition(cut.paragraph)?.lineEndBoundaries[cut.lineStart - 1];
  if (cut && !boundary) return cut.paragraph;
  const layout = tableAcquisition.acquireParagraph(
    candidate,
    source,
    request.acquired.flowBounds.widthPt,
    request.acquired.source.path,
    request.acquired.flowDomainId,
    cut ? cellParagraphAcquisition(request.acquired)?.borderEdges : undefined,
    inheritedAuthority,
    // A story table's paragraph keeps its own story (headers, notes).
    request.acquired.source,
    cut && boundary ? { boundary, sourceRangeStart: cut.paragraph.lines[cut.lineStart]!.range.start } : undefined,
  );
  if (!cut) return layout;
  return layout.lines.length > 0 ? joinCutParagraph(cut, layout) : cut.paragraph;
}

/** Bound acquirers per session callback, owner section context, page
 * and results of reference fields. The
 * paragraph acquisition cache keys on the acquirer's identity, so equal
 * authority must yield the identical function. */
const boundCompleteStoryAcquirers = new WeakMap<
  NonNullable<BodyAcquisitionState['acquireCompleteTextBoxStory']>,
  WeakMap<SectionLayoutContext, WeakMap<object, Map<number, CompleteTextBoxStoryAcquirer>>>
>();

/** Bind nested complete-story acquisition to the section and page of the exact
 * state that contains the text box (body location, table cell or story
 * candidate), never to the session's current body location. */
function completeTextBoxStoryAcquirerFor(
  owner: BodyAcquisitionState,
): CompleteTextBoxStoryAcquirer | undefined {
  const acquire = owner.acquireCompleteTextBoxStory;
  if (!acquire) return undefined;
  const { sectionLayout, pageIndex } = owner;
  const references = owner.layoutServices && referenceResultsOf(owner.layoutServices);
  let bySection = boundCompleteStoryAcquirers.get(acquire);
  if (!bySection) {
    bySection = new WeakMap();
    boundCompleteStoryAcquirers.set(acquire, bySection);
  }
  let byPage = bySection.get(sectionLayout);
  if (!byPage) {
    byPage = new WeakMap();
    bySection.set(sectionLayout, byPage);
  }
  // By identity: the texts of one pass are one object.
  let bound = byPage.get(references ?? sectionLayout)?.get(pageIndex);
  if (!bound) {
    const authority = Object.freeze({ sectionLayout, pageIndex, ...(references ? { references } : {}) });
    bound = (request) => acquire(authority, request);
    const pages = byPage.get(references ?? sectionLayout) ?? new Map<number, CompleteTextBoxStoryAcquirer>();
    byPage.set(references ?? sectionLayout, pages.set(pageIndex, bound));
  }
  return bound;
}

/** Acquire a text box's complete story with its owner's section, page and
 * frame as authority. The section-keyed story cache stays shared because its
 * key includes the full section context. */
/** Whether a text-box story's outermost host is a header or footer story.
 * A text-box story instance is `<host story>:<host instance>:<path>`, nested
 * text boxes prefixing further `textbox` hosts. */
function textBoxStoryHostedByHeaderFooter(source: SourceRef): boolean {
  if (source.story !== 'textbox') return false;
  const host = source.storyInstance.split(':').find((token) => token !== 'textbox');
  return host === 'header' || host === 'footer';
}

function acquireCompleteBodyTextBoxStory(
  owner: CompleteTextBoxStoryOwner,
  storyAcquisitionContext: BodyStoryAcquisitionContext,
  request: Parameters<CompleteTextBoxStoryAcquirer>[0],
): ReturnType<CompleteTextBoxStoryAcquirer> {
  // An upright physical text box is horizontal: it keeps the owner section's
  // physical page box but not that section's native frame.
  const { sectionFlow: _sectionFlow, ...sectionLayout } = owner.sectionLayout;
  const section =
    request.coordinateSpace === 'upright-physical'
      ? {
          ...sectionLayout,
          geometry: physicalSectionGeometry(
            owner.sectionLayout.geometry,
            sectionWritingMode(owner.sectionLayout),
          ),
          textDirection: 'lrTb',
        }
      : owner.sectionLayout;
  const { references } = owner;
  return acquireBodyStoryLayout(storyAcquisitionContext, {
    source: request.source,
    pageIndex: owner.pageIndex,
    section,
    container: request.container,
    ...(request.pageFrames ? { pageFrames: request.pageFrames } : {}),
    ...(references ? { references } : {}),
  });
}

function openConcreteBodyLayoutSession(
  dependencies: ConcreteBodyKernelContext,
  input: import('./body-layout-kernel.js').BodyLayoutSessionInput,
  services: LayoutServices,
  options: LayoutOptions,
): BodyLayoutSession {
  const {
    source,
    measureContext,
    resolvedLocalFonts,
    documentFontFamilyClasses,
    publicAnchorBridge,
    effectiveTablePositioning,
  } = dependencies;
  if (!measureContext) throw new Error('Body layout acquisition requires a measurement context');
  // WORD_PAGE_BREAK_LINE_OCCUPANCY: the families visible content demands
  // (rendered families, the theme faces), built on the first break line.
  let demandedFamilyKeys: ReadonlySet<string> | undefined;
  const demandedFamilies = () => demandedFamilyKeys ??= new Set(
    [...source.fonts.renderedFamilies, source.fonts.majorFamily, source.fonts.minorFamily]
      .map((family) => family?.trim().toLowerCase())
      .filter((family): family is string => !!family),
  );
  const physicalSection: SectionProps = {
    ...source.section,
    ...input.section.geometry,
    textDirection: input.section.textDirection,
    vAlign: input.section.verticalAlignment,
  };
  const section = isVerticalTextDirection(physicalSection.textDirection)
    ? verticalLayoutSection(physicalSection, input.section.sectionFlow)
    : physicalSection;
  const fallbackCompat = input.withoutFloatMoves ? withoutFloatMoves(source.documentLayoutSettings.compat) : undefined;
  const state = buildMeasureState(
    measureContext,
    section,
    documentFontFamilyClasses,
    fallbackCompat ? { ...source.documentLayoutSettings, compat: fallbackCompat } : source.documentLayoutSettings,
    resolvedLocalFonts,
    services,
    options,
    input.section.sectionFlow,
  );
  // Markup view only: resolve tracked-change author colours once per
  // session from the document run order of the source (first-appearance
  // policy, layout/track-changes.ts). The default final-view variant
  // never builds or carries this.
  if (options.showTrackedChanges === true) {
    state.revisionAuthorColor = createRevisionAuthorColorResolver(source.blocks);
  }
  const sourceFootnotes = source.blocks.footnotes;
  const sourceEndnotes = source.blocks.endnotes;
  const noteSettings = source.bodyLayoutInput.noteLayoutSettings;
  // §17.11.4/.5/.11/.12 numbering: each reference takes its section's rule
  // (format, numStart, numRestart); the map holds display values, and every
  // automatic note's format is kept beside it.
  // The body of the final view keeps its deleted references (final_view.rs),
  // which count in both views (WORD_SECTION_NOTE_NUMBERING).
  const documentNumbering = {
    footnote: noteSettings?.footnoteNumbering ?? { format: wordNoteNumberFormat('footnote', undefined), start: 1 },
    endnote: noteSettings?.endnoteNumbering ?? { format: wordNoteNumberFormat('endnote', undefined), start: 1 },
  };
  const sectionNumbering = noteSettings?.sectionNoteNumbering;
  // §17.11.19 eachPage uses the reference-page map chosen by pagination
  // convergence, shared by the body marks and the acquired note stories.
  const footnoteNumbering = fieldAcquisitionContextOf(services).footnoteNumbering;
  const numbered = (kind: 'footnote' | 'endnote', notes: typeof sourceFootnotes) => buildSectionedNoteNumbers(
    notes,
    source.blocks.body,
    kind,
    // A section without its own sectPr entry (an omitted final body sectPr)
    // takes the defaults, never the previous section's numbering.
    (sectionIndex) => sectionNumbering?.[sectionIndex]?.[kind] ?? documentNumbering[kind],
    undefined,
    kind === 'footnote' ? footnoteNumbering : undefined,
  );
  const footnoteNumbers = numbered('footnote', sourceFootnotes);
  const endnoteNumbers = numbered('endnote', sourceEndnotes);
  state.noteNumbering = {
    footnote: { format: documentNumbering.footnote.format, start: 1 },
    endnote: { format: documentNumbering.endnote.format, start: 1 },
    formats: new Map([
      ...[...footnoteNumbers.formats].map(([id, format]) => [`footnote:${id}`, format] as const),
      ...[...endnoteNumbers.formats].map(([id, format]) => [`endnote:${id}`, format] as const),
    ]),
  };
  const footnotesById = indexNotes(sourceFootnotes);
  state.noteNumbers = new Map([
    ...[...footnoteNumbers.values].map(([id, number]) => [`footnote:${id}`, number] as const),
    ...[...endnoteNumbers.values].map(([id, number]) => [`endnote:${id}`, number] as const),
  ]);
  let location = input.initialLocation;
  const pageRegistryFlowDomainId = (pageIndex: number) => `body:page:${pageIndex}:registry`;
  let floatRegistry: FloatRegistrySnapshotPt = Object.freeze({
    coordinateSpace: 'logical-page-points' as const,
    flowDomainId: pageRegistryFlowDomainId(location.pageIndex),
    entries: Object.freeze([]) as readonly FloatRegistryEntryPt[],
    nextParagraphId: 0,
  });
  let drawingCollisionRegistry: DrawingMLCollisionRegistrySnapshotPt =
    createDrawingMLCollisionRegistry(
      pageRegistryFlowDomainId(location.pageIndex),
      'logical-page-points',
    );
  const sessionState = { location, floatRegistry, drawingCollisionRegistry };
  setBodyAcquisitionLocation(services, state, sessionState, sessionState.location);
  const endnotesById = indexNotes(source.blocks.endnotes);
  // Trial misses debit the pagination-scoped miss budget and full
  // continued-note misses the pagination-scoped footnote work budget; both are
  // owned by the execution's service view, so neither resets with this
  // session or between convergence passes.
  const storyLayoutCache = createStoryLayoutCache(() => paragraphAcquisitionCacheOf(services)?.noteMiss());
  const storyAcquisitionContext: BodyStoryAcquisitionContext = {
    source,
    state,
    services,
    storyLayoutCache,
    noteSourceReuse: new WeakMap(),
    publicAnchorBridge,
    // All of these are immutable for this concrete session. Intern large exact
    // fingerprints in the pagination scope rather than copying font snapshots
    // into every retained story key. Service identity also covers un-fingerprinted
    // capabilities; fields use separate views with the same service components.
    headerFooterContext: JSON.stringify([
      options, services.allowFootnoteContinuation,
      ...[services.text, services.images, services.math].map(service => [
        paragraphAcquisitionCacheOf(services)?.objectIdentity(service),
        paragraphAcquisitionCacheOf(services)?.fingerprintOrdinal(service.fingerprint ?? null),
      ]),
      paragraphAcquisitionCacheOf(services)?.fingerprintOrdinal(services.verticalGlyphFingerprint ?? null),
      // Numbering settings and reference order are fixed by the sealed source.
      // Intern that potentially large exact value once, separately from the
      // session's small context/generation key, whose retained bytes are charged
      // to the bounded story cache (including markup resolver generations).
      paragraphAcquisitionCacheOf(services)?.fingerprintOrdinal(
        JSON.stringify([state.noteNumbering, [...(state.noteNumbering?.formats ?? [])], [...state.noteNumbers]]),
      ),
      // This resolver lazily assigns colours to story-only authors. A new
      // session owns a new generation, so markup stories must not bypass its
      // registrations by reusing a prior session's acquired paint facts.
      state.revisionAuthorColor
        ? paragraphAcquisitionCacheOf(services)?.objectIdentity(state.revisionAuthorColor) : null,
    ]),
  };
  state.acquireCompleteTextBoxStory = (owner, request) =>
    acquireCompleteBodyTextBoxStory(owner, storyAcquisitionContext, request);
  const sessionDependencies = {
    source,
    dependencies,
    services,
    state,
    sessionState,
    footnotesById,
    endnotesById,
    storyAcquisitionContext,
    pageRegistryFlowDomainId,
    measureContext,
    publicAnchorBridge,
    effectiveTablePositioning,
  };

  const tableOperations = {
    setBodyAcquisitionLocation, sourceElement, computeTablePtLayout, computeAdjacentTablePtLayouts,
    ordinaryAcquisitionInputForAdjacentGroup, reacquireBodyTableBlock,
  };
  const session: BodyLayoutSession = {
    hasPaginationFields: source.hasPaginationFields,
    eachPageFootnoteNumbers: footnoteNumbers.eachPageValues,
    measureParagraph(
      request: Parameters<NonNullable<BodyLayoutSession['measureParagraph']>>[0],
    ): ReturnType<NonNullable<BodyLayoutSession['measureParagraph']>> {
      return measureBodyParagraphEntry(sessionDependencies, request);
    },
    breakLineFamiliesDemanded(families) {
      const demanded = demandedFamilies();
      return families.every((family) => demanded.has(family.trim().toLowerCase()));
    },
    breakLineProbeObstructed() {
      // Any float on the page that paragraphWrapExclusions would project, of
      // any wrap type and anywhere (margins and outdents included): no
      // geometry is computed.
      return state.floats.some(floatWrapsText);
    },
    measureLeadingColumnBreakLine(line, sourceRef, location) {
      const candidate = { ...state };
      applyBodyAcquisitionLocationTo(services, candidate, location);
      return acquireBodyParagraphAtLocation(
        candidate, line, sourceRef, location, location.availableBounds.widthPt, true,
      ).layout.advancePt;
    },
    measureTable(
      request: Parameters<NonNullable<BodyLayoutSession['measureTable']>>[0],
    ): ReturnType<NonNullable<BodyLayoutSession['measureTable']>> {
      return measureBodyTableEntry(sessionDependencies, request, tableOperations);
    },
    planUprightBlocks: (request) => planBodyUprightBlocks(sessionDependencies, request, tableOperations),
    commitUprightBlocks: (registration) => commitBodyUprightBlocks(sessionDependencies, registration),
    uprightOccupiedBlockEndPt: () => sessionDependencies.state.uprightBlockIndex?.occupiedBlockEndPt ?? Number.NEGATIVE_INFINITY,
    uprightExclusionBlockEndPt: () => sessionDependencies.state.uprightBlockIndex?.exclusionBlockEndPt ?? Number.NEGATIVE_INFINITY,
    uprightExclusionsAhead: (blockFromPt, inlineStartPt, inlineEndPt) => {
      const index = sessionDependencies.state.uprightBlockIndex;
      if (!index || !(index.exclusionBlockEndPt > blockFromPt)) return [];
      return uprightBlockExclusionsAhead(index, blockFromPt, inlineStartPt, inlineEndPt)
        .map((entry) => entry.exclusion.bounds);
    },
    endnoteFlowsAroundUprightBlocks: (id) => !documentHoldsAnchoredItems(source)
      && endnoteSeparatorsFlowAroundUprightBlocks(source)
      && noteFlowsAroundUprightBlocks(bodyStoryRoot(source, { story: 'endnote', storyInstance: id, path: [] })),
    layoutStory: (request) => acquireBodyStoryLayout(storyAcquisitionContext, request),
    layoutNotes(
      request: Parameters<NonNullable<BodyLayoutSession['layoutNotes']>>[0],
    ): ReturnType<NonNullable<BodyLayoutSession['layoutNotes']>> {
      return layoutBodyNotes(sessionDependencies, request);
    },
    measureFollowingBlock: withWholeTablesMeasuredOnce(
      (request) => measureFollowingBodyBlock(sessionDependencies, request, tableOperations),
      () => sessionState.floatRegistry.entries.length > 0,
    ),
    prescanPageAnchors(
      request: Parameters<NonNullable<BodyLayoutSession['prescanPageAnchors']>>[0],
    ): ReturnType<NonNullable<BodyLayoutSession['prescanPageAnchors']>> {
      return prescanBodyPageAnchors(sessionDependencies, request);
    },
    measureLineNumberGlyph(
      text: Parameters<NonNullable<BodyLayoutSession['measureLineNumberGlyph']>>[0],
    ): ReturnType<NonNullable<BodyLayoutSession['measureLineNumberGlyph']>> {
      return measureBodyLineNumberGlyph(sessionDependencies, text);
    },
    resetPageAcquisition(
      next: Parameters<NonNullable<BodyLayoutSession['resetPageAcquisition']>>[0],
    ): ReturnType<NonNullable<BodyLayoutSession['resetPageAcquisition']>> {
      return resetBodyPageAcquisition(sessionDependencies, next);
    },
    registerPageStoryTables: (tables, drawings) => registerBodyPageStoryTables(sessionDependencies, tables, drawings),
    capturePageAcquisition: () => captureBodyPageAcquisition(sessionDependencies),
    moveAcquisitionCursor: (next) =>
      setBodyAcquisitionLocation(services, state, sessionState, next),
    flowRegistrySnapshot(): ReturnType<NonNullable<BodyLayoutSession['flowRegistrySnapshot']>> {
      return bodyFlowRegistrySnapshot(sessionDependencies);
    },
    commitFlowRegistryDelta(
      delta: Parameters<NonNullable<BodyLayoutSession['commitFlowRegistryDelta']>>[0],
    ): ReturnType<NonNullable<BodyLayoutSession['commitFlowRegistryDelta']>> {
      return commitBodyFlowRegistryDelta(sessionDependencies, delta);
    },
  };
  return Object.freeze(session);
}

function buildConcreteBodyLayoutKernel(dependencies: ConcreteBodyKernelContext): BodyLayoutKernel {
  return Object.freeze({
    openBodyLayoutSession(
      input: import('./body-layout-kernel.js').BodyLayoutSessionInput,
      services: LayoutServices,
      options: LayoutOptions,
    ) {
      return openConcreteBodyLayoutSession(dependencies, input, services, options);
    },
  });
}

function paraGrid(para: ParagraphLayoutSource, state: BodyMeasurementContext): DocGridCtx {
  return gridForParagraphContext(
    state,
    resolveStateParagraphLayoutContext(state, para),
  );
}

/** Resolve column widths once and retain the acquired table for one top-level
 * body occurrence (read back through retainedTableRecord). A table that
 * continues onto another flow region is measured once per region; while the
 * inline extent is unchanged the retained acquisition is identical for every
 * destination page (page-varying geometry is excluded by
 * retainedTableAcquisitionIsReusableAcrossPages), so reuse the record in
 * constant time instead of re-walking, re-laying out or re-projecting every
 * row — that made pagination cost O(flow-regions × rows), and a table paged
 * one owner segment per request would pay it per segment. */
function computeTablePtLayout(
  state: BodyAcquisitionState,
  table: TableLayoutSource,
  contentWPt: number,
  sourceIndex: number,
  // Adjacent §17.4.37 members resolve their columns from the shared logical
  // table; evaluated only when the acquisition is not memoized.
  preparedColumns?: () => Readonly<{ columns: readonly number[]; decision: LogicalTableDecision; member: TableMemberDecision }>,
  // Memo key for a prepared member; it must also identify the member's group.
  preparedPassKey?: string,
): void {
  const prior = state.retainedTablesBySourceIndex.get(sourceIndex);
  if (prior?.contentWidthPt === contentWPt && prior.reusableAcrossPages) return;
  // Another body pass of this pagination execution may already have acquired
  // this table from an identical acquisition state (retained-table-pass-cache).
  const passKey = preparedColumns
    ? preparedPassKey
    : retainedTablePassKey(state, sourceIndex, contentWPt, [table]);
  const passServices = state.layoutServices;
  const memoized = passKey !== undefined && passServices
    ? retainedTableFromPassMemo(passServices, table, passKey)
    : undefined;
  const acquired = memoized ?? (() => {
    const prepared = preparedColumns?.();
    const decision = prepared?.decision ?? singleTableDecision(table, contentWPt, state);
    const member = prepared?.member ?? decision.logical;
    // Prepared adjacent groups are outside the single-table content rule.
    const columns = prepared
      ? { widthsPt: prepared.columns }
      : resolveColumnWidths(table, contentWPt, state, decision, member);
    return acquireRetainedTable(
      table,
      columns,
      contentWPt,
      state,
      [sourceIndex],
      state.retainedTableAcquisition,
      member,
      // `word-vertical-section-cell-frame-stays-in-cell`: an upright block
      // table of a vertical section elects no carrier.
      { kind: 'story-root', story: 'body', uprightInVerticalSection: state.uprightPhysicalTable === true },
    );
  })();
  // Reusability is a property of the rows and nested tables, which the
  // column-width override below leaves untouched.
  const reusableAcrossPages = retainedTableAcquisitionIsReusableAcrossPages(acquired);
  if (!memoized && passKey !== undefined && passServices && reusableAcrossPages) {
    retainTableInPassMemo(passServices, table, passKey, acquired);
  }
  // Split rows are page-local acquisitions, but an unchanged inline extent
  // retains one authoritative track vector for the table's full occurrence.
  const retained = prior?.contentWidthPt === contentWPt
    ? Object.freeze({
        ...acquired,
        layout: Object.freeze({
          ...acquired.layout,
          columnWidthsPt: prior.acquisition.layout.columnWidthsPt,
        }),
      })
    : acquired;
  state.retainedTablesBySourceIndex.set(sourceIndex, Object.freeze({
    sourceIndex,
    acquisition: retained,
    contentWidthPt: contentWPt,
    reusableAcrossPages,
    anchorYPt: state.y,
  }));
}

/** Acquire columns after parser-owned §17.4.37 grouping. Both pagination and
 * keep-next lookahead use this path, so no authored member can independently
 * discard a leading track or restart the logical first-row margin anchor. */
function computeAdjacentTablePtLayouts(
  state: BodyAcquisitionState,
  members: readonly Readonly<{ table: TableLayoutSource; sourceIndex: number }>[],
  contentWPt: number,
): readonly RetainedTableAcquisition[] {
  const prior = members.map(({ sourceIndex }) => state.retainedTablesBySourceIndex.get(sourceIndex));
  if (prior.every((record) => record?.contentWidthPt === contentWPt && record.reusableAcrossPages)) {
    return prior.map((record) => record!.acquisition);
  }
  // Members memoize under the state key plus the group composition: each
  // member's columns and decision derive from the whole logical table. The
  // member's own source index keeps a table object that a source reuses for
  // two occurrences from receiving the other occurrence's acquisition.
  const stateKey = retainedTablePassKey(
    state,
    -1,
    contentWPt,
    members.map(({ table }) => table),
  );
  const groupPassKey = stateKey === undefined
    ? undefined
    : `${stateKey}|adjacent:${members.map(({ sourceIndex }) => sourceIndex).join(',')}`;
  let group: ReturnType<typeof resolveAdjacentTableGroup> | undefined;
  return members.map(({ table, sourceIndex }, i) => {
    computeTablePtLayout(state, table, contentWPt, sourceIndex, () => {
      group ??= resolveAdjacentTableGroup(state, members, contentWPt);
      const member = group.decision.members[i]!;
      return {
        columns: group.logicalColumns ?? resolveColumnWidths(table, contentWPt, state, group.decision, member).widthsPt,
        decision: group.decision,
        member,
      };
    }, groupPassKey === undefined ? undefined : `${groupPassKey}|member:${sourceIndex}`);
    return retainedTableRecord(state, sourceIndex).acquisition;
  });
}

function resolveAdjacentTableGroup(
  state: BodyAcquisitionState,
  members: readonly Readonly<{ table: TableLayoutSource; sourceIndex: number }>[],
  contentWPt: number,
): Readonly<{ decision: LogicalTableDecision; logicalColumns: readonly number[] | null }> {
  const first = members[0]!.table;
  const commonFrame = members.every(({ table }) => table.bidiVisual === first.bidiVisual
    && table.jc === first.jc && table.tblInd === first.tblInd);
  const commonGrid = members.every(({ table }) => table.colWidths.length === first.colWidths.length
    && table.colWidths.every((width, i) => width === first.colWidths[i]));
  // §17.4.37: resolve measured table-wide properties only after concatenating
  // logical rows. Keep each row's resolved margins/lexical constraints, but
  // WORD_FIRST_ROW_TABLE_EXCEPTION_SCOPE selects width/layout/indent from
  // the first logical row, which also owns the leading cell-margin anchor.
  // Differing authored frames/grids retain the established union policy.
  const sources = members.map(({ table }) => state.acquisitionInputs.tableSourceAcquisitionInput(table));
  const logicalTable = Object.freeze({
    ...first, rows: Object.freeze(members.flatMap(({ table }) => table.rows)),
  });
  const logicalRows = Object.freeze(sources.flatMap((source) => source.format.rows));
  const logicalSource: TableSourceAcquisitionInput = Object.freeze({
    semantic: Object.freeze({ ...sources[0]!.semantic, rows: Object.freeze(sources.flatMap((source) => source.semantic.rows)) }),
    lexical: Object.freeze({ ...sources[0]!.lexical, rows: Object.freeze(sources.flatMap((source) => source.lexical.rows)) }),
    format: Object.freeze({
      ...sources[0]!.format, rows: logicalRows, firstRowException: logicalRows[0]?.exception ?? null,
    }),
  });
  const decision = decideLogicalTable(logicalTable, logicalSource,
    members.map(({ table }, i) => ({ table, source: sources[i]! })), contentWPt,
    tableDecisionEnvironment(state), commonFrame, commonGrid,
    (candidate) => spacedAutoFitContentWidthsPt(acquireTableColumnInput(logicalTable, contentWPt, state, candidate)) !== null);
  const logicalColumns = decision.usesLogicalProperties
    ? resolveColumnWidths(logicalTable, contentWPt, state, decision, decision.logical).widthsPt : null;
  return { decision, logicalColumns };
}

/**
 * Acquire the parser/style facts and intrinsic content constraints required by
 * ECMA-376 §17.18.87, then resolve the shared table grid. `tblGrid` is the
 * initial grid, not an oracle containing an application's previous result;
 * authored `tblW`, `tcW`, `wBefore`, and `wAfter` remain active constraints.
 * Exported for the table-layout integration tests.
 */
function tableDecisionEnvironment(state: BodyMeasurementContext) {
  return {
    compat: state.layoutSettings.compat,
    story: state.storyContext?.story,
    topLevel: state.storyContext?.containers.length === 0,
    singleColumn: state.sectionLayout?.columns.length === 1,
    textDirection: state.sectionLayout.textDirection,
    quarterTurnedStory: state.storyContext?.quarterTurned === true,
    uprightTable: state.uprightPhysicalTable === true,
    inTableCell: state.storyContext?.containers.some((container) => container.kind === 'tableCell') ?? false,
    tableCellDepth: state.storyContext?.containers.filter((container) => container.kind === 'tableCell').length ?? 0,
    contentX: state.contentX,
    pageWidth: state.pageWidth,
  };
}

function singleTableDecision(
  table: TableLayoutSource, contentWPt: number, state: BodyMeasurementContext,
  hostCellRuleInsetPt?: Readonly<{ leftPt: number; rightPt: number }>,
): LogicalTableDecision {
  const source = state.acquisitionInputs.tableSourceAcquisitionInput(table);
  return decideLogicalTable(table, source, [{ table, source }], contentWPt,
    hostCellRuleInsetPt ? { ...tableDecisionEnvironment(state), hostCellRuleInsetPt } : tableDecisionEnvironment(state), true, true,
    (candidate) => spacedAutoFitContentWidthsPt(acquireTableColumnInput(table, contentWPt, state, candidate)) !== null);
}

function resolveColumnWidths(
  table: TableLayoutSource,
  contentWPt: number,
  state: BodyMeasurementContext,
  decision = singleTableDecision(table, contentWPt, state),
  member = decision.logical,
): RetainedTableColumns {
  const acquireInput = (selected: TableMemberDecision) => acquireTableColumnInput(table, contentWPt, state, selected);
  if (member.contentResolution) {
    const widthsPt = contentResolutionWidthsPt(acquireInput(member));
    if (widthsPt !== null) {
      return { widthsPt, contentInset: member.contentResolutionInset };
    }
    // The previous solver needs the previous intrinsic measurements too.
    member = withoutContentResolution(member);
  }
  const input = acquireInput(member);
  const normalized = decision.dropsUnusedLeadingGrid ? {
    ...input,
    gridWidthsPt: input.gridWidthsPt.map((width, i) => i === 0 ? 0 : width),
    gridWidthKeys: input.gridWidthKeys?.map((key, i) => i === 0 ? null : key),
    rows: input.rows.map((row) => ({ ...row, before: null })),
  } : input;
  return { widthsPt: resolveTableColumnWidths(normalized) };
}

function withoutContentResolution(member: TableMemberDecision): TableMemberDecision {
  return { ...member, contentResolution: false, contentResolutionInset: false };
}

/** The grid columns a table's rows reach, before its columns are resolved:
 * the grid as acquisition counts it once they are. */
function sourceColumnCount(table: TableLayoutSource): number {
  return table.rows.reduce((count, row) => {
    const span = row.cells.reduce((sum, cell) => sum + Math.max(1, cell.colSpan), 0);
    return Math.max(count, Math.max(0, row.gridBefore ?? 0) + span);
  }, table.colWidths?.length ?? 0);
}

/** Half the table's own left and right rules, which its border box adds to
 * its grid in compatibility mode 15. */
function outerHalfRulesPt(table: TableLayoutSource): number {
  const visible = (border: { width: number; style: string } | null | undefined): number =>
    (border && border.style !== 'nil' && border.style !== 'none' ? Math.max(0, border.width) : 0);
  return (visible(table.borders.left) + visible(table.borders.right)) / 2;
}

function acquireTableColumnInput(
  table: TableLayoutSource,
  contentWPt: number,
  state: BodyMeasurementContext,
  decision: TableMemberDecision,
): TableColumnLayoutInput {
  const format = decision.source.format;
  const { maximumTableWidthPt, isFixedNestedTable,
    contentGrowth, forcedFitOuterMarginsPt } = decision;
  // WORD_JUSTIFICATION_PUNCTUATION_HANG admission of the cells measured
  // below, entered exactly as cell acquisition enters them (createCellState).
  const tableOwnerStory = state.storyContext ?? BODY_STORY_CONTEXT;
  const intrinsicWidthsForTable = (
    owner: TableLayoutSource,
    ownerDecision = decision,
    ownerStory: StoryContext = tableOwnerStory,
  ): ((cell: DeepReadonly<DocTableCell>, preferredWidth: TablePreferredWidthConstraint | null) => ReturnType<typeof measureTableCellIntrinsicWidths>) => {
    const ownerFormat = ownerDecision.source.format;
    const ownerLayout = ownerDecision.effectiveLayout;
    const ownerMargins = new WeakMap<object, Readonly<{ left: number; right: number }>>();
    // WORD_AUTOFIT_CONTENT_RESOLUTION: in mode 15 content keeps clear of each
    // side by the cell margin (half a point when omitted) or, if larger, by
    // half the collapsed rule on that side: the rules cell layout reads
    // (table-acquisition.ts), the cell that opens a vertical merge owning
    // those of its rows.
    const columnCount = ownerDecision.contentResolutionInset ? sourceColumnCount(owner) : 0;
    const sideRules = ownerDecision.contentResolutionInset ? tableSideRulesByRow(owner, ownerFormat, columnCount) : null;
    owner.rows.forEach((row, rowIndex) => {
      let columnStart = Math.max(0, Math.min(columnCount, row.gridBefore ?? 0));
      row.cells.forEach((cell, cellIndex) => {
        const cellFormat = ownerFormat.rows[rowIndex]?.cells[cellIndex];
        const margins = cellFormat?.marginsPt ?? effCellMargins(cell, owner);
        const rules = sideRules?.[rowIndex]?.get(columnStart);
        columnStart += Math.min(Math.max(1, cell.colSpan), Math.max(0, columnCount - columnStart));
        if (!rules) {
          ownerMargins.set(cell, margins);
          return;
        }
        const omittedPt = cellFormat?.horizontalMarginsOmitted === true ? 0.5 : 0;
        ownerMargins.set(cell, wordMode15CellSideInsetsPt(margins, omittedPt, rules));
      });
    });
    return (cell, preferredWidth) => {
      const verticalMode = verticalCellMode(cell as Parameters<typeof verticalCellMode>[0]);
      if (verticalMode !== undefined && ownerLayout !== 'fixed' && !state.layoutSettings.compat.rotatedTextSizesTable) {
        // WORD_ROTATED_CELL_AUTO_FIT_WIDTH: the unwrapped lines, as cell
        // acquisition measures them, stand across the column.
        const cellState = withTableCellStory({ ...state, storyContext: ownerStory }, false, verticalMode);
        const environment = paragraphMeasurementEnvironment(cellState);
        const margins = ownerMargins.get(cell as object) ?? effCellMargins(cell, owner);
        const insetPt = margins.left + margins.right;
        let extentPt = insetPt;
        if (cell.content.every((block) => block.type === 'paragraph' && wordAutofitEmptyParagraphHasNoIntrinsicContent(block))) {
          return { minWidthPt: insetPt, maxWidthPt: insetPt, horizontalInsetPt: insetPt };
        }
        let previous: ParagraphLayoutSource | null = null;
        let previousAfterPt = 0;
        let pictureWidthPt = 0;
        for (const paragraph of cell.content) {
          if (paragraph.type !== 'paragraph') continue;
          const measured = measureParagraph(paragraph, resolveStateParagraphLayoutContext(cellState, paragraph), {
            startYPt: 0, paragraphXPt: 0, availableWidthPt: Number.MAX_SAFE_INTEGER,
            maximumYPt: Number.POSITIVE_INFINITY, suppressSpaceBefore: true,
          }, { context: state.ctx, fontFamilyClasses: state.fontFamilyClasses }, environment);
          extentPt += paragraphGapPt(previous, paragraph, previousAfterPt, measured.requestedSpaceBeforePt,
            paragraphGapFoldOf(state.layoutSettings.compat)) + measured.contentEndYPt - measured.contentStartYPt;
          previous = paragraph;
          previousAfterPt = measured.requestedSpaceAfterPt;
          pictureWidthPt = Math.max(pictureWidthPt, wordAutofitWrappingPictureWidthPt(paragraph));
        }
        extentPt = Math.max(extentPt + previousAfterPt, insetPt + pictureWidthPt);
        return { minWidthPt: extentPt, maxWidthPt: extentPt, horizontalInsetPt: insetPt };
      }
      const cellStory = enterTableCellStoryContext(ownerStory, tableCellFlowsHorizontally(cell));
      // A cell laid out in a rotated frame (verticalCellMode) holds no
      // horizontal lines, which cell acquisition enters it with; the intrinsic
      // measurement keeps the parent's other environment policies.
      const cellRotated = verticalMode !== undefined;
      const cellEnvironment = (): ReturnType<typeof paragraphMeasurementEnvironment> => {
        const environment = paragraphMeasurementEnvironment(state, cellStory);
        // An upright table of a vertical section holds horizontal lines
        // (tableCellOwnerState), as its cells are laid out.
        const flows = !cellRotated && (state.uprightPhysicalTable
          ? storyHoldsHorizontalLines(cellStory)
          : environment.horizontalLineFlow === true);
        if (flows === (environment.horizontalLineFlow === true)) return environment;
        if (flows) return { ...environment, horizontalLineFlow: true };
        const { horizontalLineFlow: _horizontal, ...rotated } = environment;
        return rotated;
      };
      return measureTableCellIntrinsicWidths(
        cell,
        ownerMargins.get(cell as object) ?? effCellMargins(cell, owner),
        {
          paragraph: (paragraph) => {
            const baseContext = resolveParagraphLayoutContext(
              state.layoutSettings,
              state.sectionLayout,
              state.storyContext ?? BODY_STORY_CONTEXT,
              paragraph,
            );
            const markerInput = paragraph.numbering
              ? state.acquisitionInputs.numberingMarkerShapeInput(
                  paragraph.numbering,
                  getDefaultFontSize(paragraph),
                )
              : undefined;
            const cellContext = cellStory.closingMarkHangAdmitted
              ? baseContext : withoutCjkClosingMarkHang(baseContext);
            const context = applyNumberingBodyOffset(cellContext, {
              numbering: paragraph.numbering,
              ...(markerInput ? { markerInput } : {}),
              authoredFirstIndentPt: paragraph.indentFirst,
              tabStops: paragraph.tabStops,
              defaultTabPt: state.defaultTabPt,
              service: state.layoutServices?.text,
              clusterGeometry: false,
              compat: state.layoutSettings.compat,
              verticalGlyphs: uprightLineGlyphs(state),
            });
            const numbering = context.numberingMarkerGeometry
              ?? (paragraph.numbering && markerInput && state.layoutServices?.text
                ? resolveNumberingMarkerGeometry(paragraph.numbering, markerInput, {
                    authoredFirstIndentPt: paragraph.indentFirst,
                    leadingIndentPt: context.baseRtl ? context.physicalIndentRightPt : context.physicalIndentLeftPt,
                    tabStops: paragraph.tabStops,
                    defaultTabPt: state.defaultTabPt,
                    compat: state.layoutSettings.compat,
                    verticalGlyphs: uprightLineGlyphs(state),
                  }, state.layoutServices.text, false)
                : undefined);
            const intrinsic = measureParagraphIntrinsicWidths(
              paragraph,
              context,
              // §17.18.87 defines maximum content width without soft wrapping.
              // Capping it at the band loses the relative demand of two growing
              // columns (notably the 5:1 control). Only the measured auto-column
              // growth path needs this uncapped interval; preferred and nested
              // paths retain their existing measurement ceiling.
              ownerDecision.contentResolution || (contentGrowth === 'band' && owner === table && ownerLayout !== 'fixed'
                && preferredWidth === null)
                ? Number.MAX_SAFE_INTEGER
                : contentWPt,
              { context: state.ctx, fontFamilyClasses: state.fontFamilyClasses },
              cellEnvironment(),
              numbering,
              { preserveWhitespaceOnlyContent: true },
            );
            if (cell.noWrap !== true || preferredWidth?.kind === 'dxa' || ownerLayout === 'fixed') return intrinsic;
            // The nonbreaking text interval is independent of first-line
            // positioning. Probe without a line-width ceiling: the ordinary
            // maxWidthPt is capped at contentWPt, which is too small for an
            // AutoFit noWrap minimum when tcW is omitted (§17.4.29, §17.4.71).
            // Ordinary min/max still use the authored indent and width limit.
            const unpositioned = measureParagraphIntrinsicWidths(
              paragraph,
              { ...context, firstIndentPt: 0 },
              Number.MAX_SAFE_INTEGER,
              { context: state.ctx, fontFamilyClasses: state.fontFamilyClasses },
              cellEnvironment(),
              numbering,
              { preserveWhitespaceOnlyContent: true },
            );
            return { ...intrinsic, noWrapWidthPt: unpositioned.maxWidthPt };
          },
          nestedTable: (nested) => {
            const source = state.acquisitionInputs.tableSourceAcquisitionInput(nested);
            const nestedMember = decideLogicalTable(nested, source, [{ table: nested, source }], contentWPt,
              { ...tableDecisionEnvironment(state), topLevel: false, inTableCell: true,
                tableCellDepth: (tableDecisionEnvironment(state).tableCellDepth ?? 0) + 1 }).logical;
            const project = (member: TableMemberDecision) => {
              const intrinsic = intrinsicWidthsForTable(nested, member, cellStory);
              return projectTableColumnLayoutInput(source, contentWPt,
                (row, cellIndex, preferred) => intrinsic(nested.rows[row]!.cells[cellIndex]!, preferred), contentWPt);
            };
            const resolved = ownerDecision.contentResolution && nestedMember.contentResolution
              ? contentResolutionIntrinsicWidths({ ...project(nestedMember), contentResolution: true }) : null;
            const nestedWidths = resolved ?? measureTableIntrinsicWidths(project(withoutContentResolution(nestedMember)));
            // WORD_AUTOFIT_CONTENT_RESOLUTION: in mode 15 a nested table
            // without cell spacing takes its grid and half its outer rules.
            const rulesPt = ownerDecision.contentResolution && state.layoutSettings.compat.tableMode15Geometry
              && nestedMember.source.format.rows.every((row) => row.cellSpacingPt === 0)
              ? outerHalfRulesPt(nested) : 0;
            return rulesPt > 0
              ? { minWidthPt: nestedWidths.minWidthPt + rulesPt, maxWidthPt: nestedWidths.maxWidthPt + rulesPt }
              : nestedWidths;
          },
        },
        ownerLayout,
        preferredWidth,
      );
    };
  };
  const maximumWidthPt = isFixedNestedTable
    // ECMA-376 §17.18.87: the containing cell is not an implicit tblW.
    ? null
    // §17.18.87 fixed tracks are final in flow: Windows Word 16.0 #1881
    // controls keep them beyond a text box's inner width, the body column and
    // a two-column section's column, for left, centred and right tables.
    // Floating tables keep the page ceiling (unmeasured).
    : format.ordinaryFlow ? (decision.effectiveLayout === 'fixed' ? null : maximumTableWidthPt)
      : Math.max(contentWPt, state.pageWidth);
  const intrinsicWidths = intrinsicWidthsForTable(table);
  const columnInput = projectTableColumnLayoutInput(decision.source, decision.percentWidthBasePt,
    (rowIndex, cellIndex, preferred) => intrinsicWidths(table.rows[rowIndex]!.cells[cellIndex]!, preferred),
    maximumWidthPt, decision.spacingGeometry);
  return {
    ...columnInput,
    outerMarginAllowancePt: forcedFitOuterMarginsPt,
    contentResolution: decision.contentResolution,
    ...(decision.contentResolution && state.layoutSettings.compat.tableMode15Geometry
      ? { contentResolutionCeilingInsetPt: outerHalfRulesPt(table) } : {}),
    // The one-line share of a span and an absolute tblW past the ceiling are
    // measured for a top-level table only.
    ...(decision.contentResolution && !tableDecisionEnvironment(state).inTableCell
      ? { contentResolutionTopLevel: true } : {}),
    // The ceiling an automatic table is held to is measured for the leading
    // indent band and, in mode 15, for an unindented or nested table.
    contentResolutionCeilingEstablished: decision.usesLeadingIndentBand
      || (state.layoutSettings.compat.tableMode15Geometry
        && (decision.tableIndentPt === 0 || tableDecisionEnvironment(state).inTableCell)),
    growUnpreferredColumns: contentGrowth === 'band' ? true : contentGrowth === 'nonbinding' ? 'nonbinding' : false,
    // The ceiling the intrinsic maxima above were capped at.
    contentBandPt: contentWPt,
  };
}

// ===== Text frames & drop caps (ECMA-376 §17.3.1.11) =====

/**
 * One point-space line height of the anchor (following non-frame) paragraph,
 * used to
 * size a drop cap by `lines` (§17.3.1.11). The drop cap height equals
 * `lines` × this. Scans `elements` after the frame element for the first
 * non-frame paragraph; falls back to the frame paragraph's own single-line
 * height when none follows (a degenerate trailing frame).
 */
/** Source index of the first paragraph of the run of consecutive framed
 * paragraphs (any frame groups) containing `index`: the frames sharing one
 * preceding text block (WORD_TEXT_FRAME_PRECEDING_TEXT_PUSH). */
function frameRunStartIndex(
  elements: readonly LayoutStoryBlock[],
  index: number,
): number {
  let start = index;
  while (start > 0) {
    // The continuation of a shared frame split by a later member's
    // pageBreakBefore starts a new run: the members before the break keep
    // their own page (WORD_FRAME_MEMBER_PAGE_BREAK_SPLITS_FRAME). A break on
    // a differing frame inside a run is unmeasured and keeps the run.
    const current = elements[start];
    const currentGroup = current?.type === 'paragraph' ? bodyFrameGroupFor(current) : undefined;
    if (currentGroup?.continuesSplitFrame && currentGroup.owner === current) break;
    const previous = elements[start - 1];
    if (previous?.type !== 'paragraph' || !previous.framePr) break;
    start -= 1;
  }
  return start;
}

// The first unframed paragraph after a run of framed ones. Every member of a
// frame group finds the same one, so it is found once per group (keyed by its
// last member); scanning for it per member made a group of n members cost
// O(n^2).
const frameAnchorParagraphs = new WeakMap<
  readonly LayoutStoryBlock[],
  WeakMap<LayoutParagraphBlock, LayoutParagraphBlock | null>
>();

function frameAnchorParagraph(
  elements: readonly LayoutStoryBlock[],
  frameEl: LayoutParagraphBlock,
): LayoutParagraphBlock | null {
  let byLast = frameAnchorParagraphs.get(elements);
  if (!byLast) {
    byLast = new WeakMap();
    frameAnchorParagraphs.set(elements, byLast);
  }
  // Members are adjacent framed paragraphs, so the scan from the last one
  // reaches the same paragraph as the scan from any member.
  const last = bodyFrameGroupFor(frameEl)?.members.at(-1) ?? frameEl;
  const known = byLast.get(last);
  if (known !== undefined) return known;
  const lastIndex = elements.indexOf(last);
  const start = lastIndex >= 0 ? lastIndex : elements.indexOf(frameEl);
  let anchor: LayoutParagraphBlock | null = null;
  for (let j = start + 1; j < elements.length; j++) {
    const e = elements[j];
    if (e.type !== 'paragraph') continue;
    if (e.framePr) continue; // adjacent frame paragraphs are part of the frame
    anchor = e;
    break;
  }
  if (lastIndex >= 0) byLast.set(last, anchor);
  return anchor;
}

// Historical name retained while this renderer helper remains on the C3
// migration inventory; the returned value is now canonical points.
function frameAnchorLineHeightPx(
  elements: readonly LayoutStoryBlock[],
  frameEl: LayoutParagraphBlock,
  state: BodyMeasurementContext,
): number {
  const p = frameAnchorParagraph(elements, frameEl);
  if (p) {
    return paragraphMarkLineHeight(
      p,
      1,
      paraGrid(p, state),
      resolveBodyParagraphLayoutContext(state, p).hasRuby,
      state.docEastAsian,
      state.ctx,
      state.fontFamilyClasses,
      p.lineSpacing,
      state.resolvedLocalFonts,
      state.layoutServices?.text,
      state.acquisitionInputs.paragraphMarkShapeInput(p),
      state.layoutSettings.compat.useFeLayout,
    );
  }
  const fp = frameEl;
  return paragraphMarkLineHeight(
    fp,
    1,
    paraGrid(fp, state),
    resolveBodyParagraphLayoutContext(state, fp).hasRuby,
    state.docEastAsian,
    state.ctx,
    state.fontFamilyClasses,
    fp.lineSpacing,
    state.resolvedLocalFonts,
    state.layoutServices?.text,
    state.acquisitionInputs.paragraphMarkShapeInput(fp),
    state.layoutSettings.compat.useFeLayout,
  );
}

/** Border adjacency inside one story-local frame group (ECMA-376 §17.3.1.11). */
function storyFrameBorderEdges(
  group: BodyFrameGroup<LayoutParagraphBlock>,
  paragraph: LayoutParagraphBlock,
  fold: ParagraphGapFold,
): ReturnType<typeof resolveParagraphBorderEdges> {
  const index = group.members.indexOf(paragraph);
  return resolveParagraphBorderEdges(
    group.members[index - 1] ?? null,
    paragraph,
    group.members[index + 1] ?? null,
    true,
    false,
    fold,
  );
}

type FrameMemberInputs = Readonly<{
  contexts: readonly ReturnType<typeof resolveBodyParagraphLayoutContext>[];
  borderEdges: readonly (ParagraphBorderEdges | undefined)[];
  borderExtentsPt: readonly number[];
}>;

// The member-derived acquisition inputs of a frame group, kept while every
// state fact they read is unchanged. Each member of a group resolves the
// same group; rebuilding these per member made a group of n members cost
// O(n^2). Equal facts give equal arrays, so the acquisition is unchanged.
const frameMemberInputsCache = new WeakMap<BodyAcquisitionState, WeakMap<object, Readonly<{
  facts: readonly unknown[];
  inputs: FrameMemberInputs;
}>>>();

function frameMemberInputs(
  group: BodyFrameGroup<LayoutParagraphBlock>,
  state: BodyAcquisitionState,
  borderEdgesFor: (paragraph: LayoutParagraphBlock) => ParagraphBorderEdges | undefined,
): FrameMemberInputs {
  // Everything `resolveBodyParagraphLayoutContext` and the border callbacks read.
  const facts = [
    state.layoutSettings,
    state.sectionLayout,
    state.storyContext,
    state.acquisitionInputs,
    state.layoutServices,
    state.defaultTabPt,
    borderEdgesFor,
  ];
  let byGroup = frameMemberInputsCache.get(state);
  if (!byGroup) {
    byGroup = new WeakMap();
    frameMemberInputsCache.set(state, byGroup);
  }
  const cached = byGroup.get(group);
  if (cached && cached.facts.every((fact, index) => fact === facts[index])) return cached.inputs;
  const borderEdges = group.members.map(borderEdgesFor);
  const inputs = Object.freeze({
    contexts: group.members.map((paragraph) => resolveBodyParagraphLayoutContext(state, paragraph)),
    borderEdges,
    borderExtentsPt: group.members.map((paragraph, index) =>
      borderEdges[index]?.bottom === 'none' ? 0 : frameBottomBorderExtentPt(paragraph.borders)),
  });
  byGroup.set(group, Object.freeze({ facts, inputs }));
  return inputs;
}

/** Resolve a prepared body frame group and attach its retained member layouts. */
/** How a frame box reports its retained group, and the story context when
 * the frame lives in a header/footer story rather than the body. */
type FrameBoxAcquisitionOptions = Readonly<{
  onAcquired?: (acquired: ReturnType<typeof acquireRetainedFrameGroup>) => void;
  story?: Readonly<{ story: SourceRef['story']; storyInstance: string }>;
  borderEdgesFor?: (
    paragraph: LayoutParagraphBlock,
  ) => ReturnType<typeof bodyParagraphBorderEdgesFor>;
  /** Carried first-placement top (WORD_TEXT_FRAME_PRECEDING_TEXT_PUSH). */
  frozenYPt?: number;
  /** A header/footer page/margin frame: the story band's vertical
   * translation, so the page-coordinate box is stated in story coordinates. */
  storyBandYPt?: number;
  /** A footer's page-placed frame: its overflow clamp uses the page
   * (WORD_FOOTER_PAGE_FRAME_FIXED_BAND). */
  pageOverflowClamp?: true;
  /** BodyAcquisitionLocation.anchorMargins, for the drawings of the frame. */
  pageOpeningMargins?: BodyAcquisitionLocation['anchorMargins'];
}>;

function resolveFrameBox(
  para: ParagraphLayoutSource,
  group: BodyFrameGroup<LayoutParagraphBlock>,
  state: BodyAcquisitionState,
  anchorLineHPt: number,
  acquisition: FrameBoxAcquisitionOptions,
): FrameBox {
  const { onAcquired, story, borderEdgesFor = bodyParagraphBorderEdgesFor } = acquisition;
  const measurer = { context: state.ctx, fontFamilyClasses: state.fontFamilyClasses };
  const environment = paragraphMeasurementEnvironment(state);
  const { contexts, borderEdges, borderExtentsPt } = frameMemberInputs(group, state, borderEdgesFor);
  const horizontalBand = frameXContainer(group.framePr.hAnchor, state);
  const pointPlacement = {
    contentXPt: state.contentX,
    contentWidthPt: state.contentW,
    pageHeightPt: state.pageH,
    yPt: state.y,
    anchorLineHeightPt: anchorLineHPt,
  };
  const acquired = acquireRetainedFrameGroup(group, {
    contexts,
    inputs: group.members,
    borderEdges,
    borderExtentsPt,
    measurer,
    environment,
    containerShading: state.containerShading,
    maximumWidthPt: Math.max(0, horizontalBand.right - horizontalBand.left),
    acquisitionSession: state,
    ...(story ? { story } : {}),
    placementSignature: [
      pointPlacement.contentXPt,
      pointPlacement.contentWidthPt,
      pointPlacement.pageHeightPt,
      pointPlacement.yPt,
      pointPlacement.anchorLineHeightPt,
      acquisition.frozenYPt ?? null,
      acquisition.storyBandYPt ?? null,
      acquisition.pageOverflowClamp ?? null,
      state.pageWidth,
      state.marginLeft,
      state.marginRight,
      state.marginTop,
      state.marginBottom,
    ].join('|'),
    place: (contentWidthPt, contentHeightPt) => {
      // WORD_FRAME_ZERO_WIDTH_AUTOMATIC: a paragraph frame's authored w="0"
      // sizes it to its content (table hosts keep the exact width).
      const resolved = computeFrameBox(
        wordParagraphFrameGeometry(group.framePr),
        state,
        pointPlacement.yPt,
        contentWidthPt,
        contentHeightPt,
        pointPlacement.anchorLineHeightPt,
        acquisition.pageOverflowClamp ? 'page' : 'anchor',
      );
      // WORD_TEXT_FRAME_PRECEDING_TEXT_PUSH: a frame carried to this page keeps
      // the vertical position of its first placement; its size and horizontal
      // position do not depend on the flow cursor.
      const frozenYPt = acquisition.frozenYPt ?? (acquisition.storyBandYPt === undefined
        ? undefined : resolved.y - acquisition.storyBandYPt);
      const box = frozenYPt === undefined ? resolved : {
        ...resolved,
        y: frozenYPt,
        exTop: resolved.exTop + frozenYPt - resolved.y,
        exBottom: resolved.exBottom + frozenYPt - resolved.y,
      };
      return Object.freeze({
        bounds: Object.freeze({
          xPt: box.x,
          yPt: box.y,
          widthPt: box.w,
          heightPt: box.h,
        }),
        exclusionBounds: Object.freeze({
          xPt: box.exLeft,
          yPt: box.exTop,
          widthPt: box.exRight - box.exLeft,
          heightPt: box.exBottom - box.exTop,
        }),
      });
    },
    anchorFrames: bodyAnchorReferenceFrames(state),
    ...(acquisition.pageOpeningMargins ? { pageOpeningMargins: acquisition.pageOpeningMargins } : {}),
    acquireCompleteStory: completeTextBoxStoryAcquirerFor(state),
  });
  onAcquired?.(acquired);
  const box: FrameBox = {
    x: acquired.box.bounds.xPt,
    y: acquired.box.bounds.yPt,
    w: acquired.box.bounds.widthPt,
    h: acquired.box.bounds.heightPt,
    exLeft: acquired.box.exclusionBounds.xPt,
    exTop: acquired.box.exclusionBounds.yPt,
    exRight: acquired.box.exclusionBounds.xPt + acquired.box.exclusionBounds.widthPt,
    exBottom: acquired.box.exclusionBounds.yPt + acquired.box.exclusionBounds.heightPt,
    registerExclusion: true,
    exclusionId: acquired.box.exclusionId,
  };
  return para === group.owner
    ? box
    : { ...box, registerExclusion: false };
}

/**
 * Resolve an anchored shape's point-space bounding box {x,y,w,h}. Retained
 * drawing acquisition and float registration share this geometry so the
 * exclusion band matches the painted box.
 *
 * Mirrors the renderer's sizing: sizeRelH/sizeRelV (ECMA-376 §20.4.2.18)
 * override the static extent, and a wgp child scales by the group ratio with its
 * within-group offset scaled in step; resolveAnchorX/Y then place the box. `w`/`h`
 * may be 0/negative for degenerate line presets; a wrap shape with no area
 * registers no float.
 */
function resolveShapeBox(
  shape: DeepReadonly<ShapeRun>,
  state: AnchorFloatRegistrationState,
  paragraphTopPt: number,
): { x: number; y: number; w: number; h: number } {
  // ECMA-376 §17.6.20 + §20.4.3.x (issue #988 batch-3 adjudication ②): on a
  // vertical (tbRl) page an anchored shape's positionH/V resolve against the
  // PHYSICAL (un-rotated) page — the drawing layer is independent of the
  // section text direction, exactly like the image path (resolveAnchorBox).
  // Resolve in the physical frame, then project into the swapped logical
  // layout frame (w↔h swapped) so the float-exclusion band and the flow all
  // share one geometry. Under `word-vertical-section-physical-drawing-layer`,
  // a `paragraph`/`line`-relative positionV anchors from the PHYSICAL TOP of
  // the anchor paragraph's COLUMN. That physical y is the column
  // band's logical x start (`state.contentX`, since physical y = logical x
  // under the +90° page paint), NOT the paragraph's logical flow
  // `paragraphTopPt`, which lies on the column-progression axis.
  if (state.verticalPhys) {
    const phys = resolveShapeBox(
      shape,
      verticalPhysicalContentState(state),
      physicalColumnTopPt(state, state.verticalPhys),
    );
    return physicalAnchorBoxToLogical(state.verticalPhys, phys);
  }
  // ECMA-376 §20.4.2.18: when wp14:sizeRelH/sizeRelV is present it overrides
  // the static wp:extent for that axis. The size is `relativeFrom` container
  // size × pct.
  //
  // For a wgp group with sizeRelH, the parent group resizes and every child
  // shape scales proportionally — so a grouped child's effective width is
  // `original_width × (new_group_w / old_group_w)`, and its within-group
  // offset (carried by anchorXPt) scales by the same ratio. Standalone
  // shapes simply take `container × pct` as their width.
  let w = shape.widthPt;
  let h = shape.heightPt;
  let offsetXPt = shape.anchorXPt;
  let offsetYPt = shape.anchorYPt;
  let alignWidthPt = shape.groupWidthPt ?? null;
  let alignHeightPt = shape.groupHeightPt ?? null;
  if (shape.widthPct != null) {
    const c = xContainer(shape.widthRelativeFrom, false, state);
    const newSizePt = (c.end - c.start) * shape.widthPct;
    if (shape.groupWidthPt != null && shape.groupWidthPt > 0) {
      const ratio = newSizePt / shape.groupWidthPt;
      w = shape.widthPt * ratio;
      offsetXPt = shape.anchorXPt * ratio;
    } else {
      w = newSizePt;
    }
    alignWidthPt = newSizePt;
  }
  if (shape.heightPct != null) {
    const c = yContainer(shape.heightRelativeFrom, false, paragraphTopPt, state);
    const newSizePt = (c.end - c.start) * shape.heightPct;
    if (shape.groupHeightPt != null && shape.groupHeightPt > 0) {
      const ratio = newSizePt / shape.groupHeightPt;
      h = shape.heightPt * ratio;
      offsetYPt = shape.anchorYPt * ratio;
    } else {
      h = newSizePt;
    }
    alignHeightPt = newSizePt;
  }
  const x = resolveAnchorX(
    shape.anchorXAlign, shape.anchorXFromMargin, offsetXPt, w, state,
    shape.anchorXRelativeFrom, shape.pctPosH, alignWidthPt,
  );
  const y = resolveAnchorY(
    shape.anchorYAlign, shape.anchorYFromPara, offsetYPt, h, paragraphTopPt, state,
    shape.anchorYRelativeFrom, shape.pctPosV, alignHeightPt,
  );
  return { x, y, w, h };
}

/**
 * Resolve an anchor image's point-space box origin and dist* padding, shared
 * by legacy float registration and the canonical anchor acquisition bridge.
 *
 * X: margin-relative offsets add section.marginLeft (ECMA-376 §20.4.3.4
 * relativeFrom="margin"); otherwise anchorXPt is already page-absolute.
 * Y: paragraph-relative offsets add `paraBaseY`; otherwise page-absolute. The
 * caller supplies `paraBaseY` = the paragraph's pre-spaceBefore TOP for ALL
 * paragraph-relative floats — wrap and wrapNone alike (ECMA-376 §20.4.3.5: a
 * `positionV relativeFrom="paragraph"` float is positioned relative to the
 * paragraph that contains the anchor, i.e. its top edge before spaceBefore).
 * Page-level floats pass 0 (resolveAnchorY ignores paraBaseY for them). This is
 * the box origin BEFORE the typed float placement policy displaces it.
 *
 * Exported under a `_test` alias for the anchor-image relativeFrom wiring test
 * (the public renderer entry points consume the box internally; pin the
 * positionH/V → xContainer/yContainer plumbing at this seam).
 */
const __test_resolveAnchorBox = (
  img: ImageRun,
  state: AnchorFloatRegistrationState,
  paraBaseY: number,
): { x: number; y: number; w: number; h: number; dl: number; dr: number; dt: number; db: number } =>
  resolveAnchorBox(img, state, paraBaseY);

/** Exported for the vertical shape-anchor test (ECMA-376 §17.6.20 + §20.4.3.x,
 *  issue #988 ②): pins the physical-page resolution (and logical projection) of
 *  an anchored SHAPE's positionH/V on a vertical (tbRl) page. */
const __test_resolveShapeBox = (
  shape: ShapeRun,
  state: AnchorFloatRegistrationState,
  paragraphTopPt: number,
): { x: number; y: number; w: number; h: number } =>
  resolveShapeBox(shape, state, paragraphTopPt);

/** Exported for the vertical header/footer test (ECMA-376 §17.6.20 + §17.10.1,
 *  issue #988): pins the inverse-of-`verticalLayoutSection` page/margin mapping a
 *  vertical section's HORIZONTAL header/footer are laid out in. */
const __test_physicalLayoutSection = (logical: SectionProps): SectionProps =>
  physicalLayoutSection(logical);
const __test_verticalLayoutSection = (phys: SectionProps): SectionProps =>
  verticalLayoutSection(phys);

type AnchorScanBlock =
  | (ParagraphLayoutSource & Readonly<{ type: 'paragraph' }>)
  | DeepReadonly<Exclude<BodyElement, { type: 'paragraph' }>>
  | Extract<LayoutStoryBlock, { type: 'unsupportedTextBoxBlock' }>;

/** Exported for the page-anchor pre-scan test (ECMA-376 §20.4.3.2/§20.4.3.5):
 *  drives {@link preRegisterPageFloats} from a unit test against a stub
 *  AnchorFloatRegistrationState so we can pin which paragraphs get pre-registered and that
 *  duplicate calls are idempotent. */
const __test_preRegisterPageFloats = (
  body: readonly AnchorScanBlock[],
  startIdx: number,
  state: AnchorFloatRegistrationState,
): void => preRegisterPageFloats(body, startIdx, state);

/** Physical y of the anchor paragraph's column top: the physical top of the
 * column's logical inline band in the section frame. The counter-clockwise
 * case is generic library policy transformed through its own frame; no
 * comparison with a Word-produced reference has established that placement. */
function physicalColumnTopPt(
  state: AnchorFloatRegistrationState,
  frame: PhysicalAnchorFrame,
): number {
  return physicalInlineBandTopPt(frame, state.contentX, state.contentW);
}

/** ECMA-376 §17.6.20 + §20.4.3.x — an acquisition-state view whose page/margin geometry
 *  is the PHYSICAL (un-rotated) page, used to resolve a DrawingML anchor's
 *  `<wp:positionH/V>` against the physical page for a vertical (tbRl) section
 *  under `word-vertical-section-physical-drawing-layer`. Only
 *  the geometry fields `xContainer`/`yContainer`/`resolveAnchorX`/`resolveAnchorY`
 *  read are overridden (page size, margins, and `pageH`); everything else is
 *  the live logical state. Callers map the resolved physical box back into the
 *  logical layout frame with {@link physicalAnchorBoxToLogical}. */
function physicalAnchorState(
  state: AnchorFloatRegistrationState,
): AnchorFloatRegistrationState {
  const p = state.verticalPhys;
  if (!p) return state;
  return {
    ...state,
    pageWidth: p.pageWidth,
    marginLeft: p.marginLeft,
    marginRight: p.marginRight,
    marginTop: p.marginTop,
    marginBottom: p.marginBottom,
    pageH: p.pageHeight,
  };
}

/** ECMA-376 §17.6.20 + §20.4.3.x (issue #988 ②/④) — an acquisition-state view whose
 *  geometry AND text flags are PHYSICAL, for content that stays UPRIGHT inside a
 *  vertical (tbRl) section: anchored shapes and block tables. Under
 *  `word-vertical-section-physical-drawing-layer`, these acquire against the
 *  un-rotated physical page — cell/label text is
 *  horizontal — so on top of {@link physicalAnchorState}'s page/margin un-swap
 *  this view also re-points the content band at the physical margins and clears
 *  the vertical flags (no per-glyph counter-rotation, no +90° text-layer
 *  transform, `resolveShapeBox`/`resolveAnchorBox` take their horizontal path).
 *  `floats` is fresh: the live float set is in LOGICAL flow coordinates and must
 *  not leak into a physical-frame layout (and vice-versa). Clearing
 *  `verticalPhys` also drops any native section frame; the anchor geometry
 *  consumers of this view read only its physical page facts. */
/** Owner state for table cell content. A body table placed upright in the
 * physical page (identity paint root) owns its cells' physical frame: like an
 * upright text box, the cell content is acquired horizontally in the physical
 * page box, with no section counter-turn on its graphics, no vertical glyph
 * flags and no native section frame ({@link verticalPhysicalContentState}).
 * Every other table keeps its section-logical owner, and authored cell text
 * directions are applied by the table itself either way. */
function tableCellOwnerState(state: BodyAcquisitionState): BodyAcquisitionState {
  if (!state.uprightPhysicalTable) return state;
  const { sectionFlow: _sectionFlow, ...section } = state.sectionLayout;
  return {
    ...(verticalPhysicalContentState(state) as BodyAcquisitionState),
    // Upright content of a vertical section is outside the measured class of
    // WORD_JUSTIFICATION_PUNCTUATION_HANG although it flows lrTb here.
    storyContext: withoutClosingMarkHangAdmission(state.storyContext),
    uprightPhysicalTable: false,
    sectionLayout: {
      ...section,
      geometry: physicalSectionGeometry(
        state.sectionLayout.geometry,
        sectionWritingMode(state.sectionLayout),
      ),
      textDirection: 'lrTb',
    },
  };
}

function verticalPhysicalContentState(
  state: AnchorFloatRegistrationState,
): AnchorFloatRegistrationState {
  const p = state.verticalPhys;
  if (!p) return state;
  return {
    ...physicalAnchorState(state),
    contentX: p.marginLeft,
    contentW: p.pageWidth - p.marginLeft - p.marginRight,
    verticalCJK: false,
    verticalAllRotated: false,
    verticalPhys: undefined,
    floats: [],
  };
}

type AnchorBoxSource = Pick<ImageRun,
  | 'widthPt' | 'heightPt'
  | 'anchorXPt' | 'anchorYPt'
  | 'anchorXFromMargin' | 'anchorYFromPara'
  | 'anchorXAlign' | 'anchorYAlign'
  | 'anchorXRelativeFrom' | 'anchorYRelativeFrom'
  | 'distTop' | 'distBottom' | 'distLeft' | 'distRight'
>;

function resolveAnchorBox(
  img: AnchorBoxSource,
  state: AnchorFloatRegistrationState,
  paraBaseY: number,
): { x: number; y: number; w: number; h: number; dl: number; dr: number; dt: number; db: number } {
  const w = img.widthPt;
  const h = img.heightPt;
  const dl = img.distLeft ?? 0;
  const dr = img.distRight ?? 0;
  const dt = img.distTop ?? 0;
  const db = img.distBottom ?? 0;
  // ECMA-376 §20.4.3.1 wp:align — when positionH/V carry <wp:align>, the
  // renderer aligns the image within its relativeFrom container instead of
  // using the (discarded) posOffset. Mirrors resolveShapeBox (the ShapeRun
  // equivalent): we route X/Y through resolveAnchorX/Y with the image's own
  // box size as the align size. The raw §20.4.3.2/§20.4.3.5
  // `<wp:positionH/V>@relativeFrom` string (e.g. "margin", "topMargin") is
  // threaded through so xContainer/yContainer pick the correct container.
  // Without it a `relativeFrom="margin"` + `align="top"` image would degrade
  // to the page-relative top edge (Y=0 → inside the top margin). ImageRun
  // carries no pctPos/sizeRel, so those args remain null and the legacy boolean
  // anchorXFromMargin / anchorYFromPara hints still gate page-vs-margin when
  // no raw relativeFrom is present. When align is absent, resolveAnchorX/Y
  // fall back to the offset path.
  if (state.verticalPhys) {
    // `word-vertical-section-physical-drawing-layer`: resolve positionH/V in
    // the physical page frame independently of rotated text flow, resolve the
    // box there, then project it into the swapped logical layout frame. The
    // float-exclusion band and the retained upright painted image
    // therefore share one geometry. A `paragraph`/`line`-relative positionV
    // anchors from the physical top of the anchor paragraph's column. That y is
    // the column band's logical x start (`state.contentX`; physical y =
    // logical x under the +90° page paint) — NOT the logical flow `paraBaseY`,
    // which lies on the column-progression axis and would rotate the offset.
    const phys = physicalAnchorState(state);
    const px = resolveAnchorX(
      img.anchorXAlign, img.anchorXFromMargin ?? false, img.anchorXPt ?? 0, w, phys,
      img.anchorXRelativeFrom ?? null, null, null,
    );
    const py = resolveAnchorY(
      img.anchorYAlign, img.anchorYFromPara ?? false, img.anchorYPt ?? 0, h,
      physicalColumnTopPt(state, state.verticalPhys), phys,
      img.anchorYRelativeFrom ?? null, null, null,
    );
    const box = physicalAnchorBoxToLogical(state.verticalPhys, { x: px, y: py, w, h });
    // Rotate the dist* padding one quarter-turn with the box. Symmetric
    // wrapSquare dist is common, but rotate the labels so asymmetric dist
    // stays correct.
    const logicalDist = physicalDistToLogical(state.verticalPhys, { dl, dr, dt, db });
    return { x: box.x, y: box.y, w: box.w, h: box.h, ...logicalDist };
  }
  const x = resolveAnchorX(
    img.anchorXAlign, img.anchorXFromMargin ?? false, img.anchorXPt ?? 0, w, state,
    img.anchorXRelativeFrom ?? null, null, null,
  );
  const y = resolveAnchorY(
    img.anchorYAlign, img.anchorYFromPara ?? false, img.anchorYPt ?? 0, h, paraBaseY, state,
    img.anchorYRelativeFrom ?? null, null, null,
  );
  return { x, y, w, h, dl, dr, dt, db };
}

/** Register float exclusions from a paragraph's anchored images, charts, and
 *  shapes so body text wraps around retained drawings
 *  (ECMA-376 §20.4.2.16/.17).
 *
 *  Page-level floats (positionV relativeFrom ∈ {page, margin, *Margin, column},
 *  ECMA-376 §20.4.3.2/§20.4.3.5) are skipped when this paragraph was already
 *  pre-registered at the current page's start by {@link preRegisterPageFloats}
 *  — re-registering would double-stamp the FloatRect.
 *  Paragraph-local floats (`paragraph`/`line`/`character`) keep the per-
 *  paragraph path so their Y stays anchored at this paragraph's top. */
function registerAnchorFloats(
  para: ParagraphLayoutSource,
  state: AnchorFloatRegistrationState,
  paragraphAnchorY: number,
): void {
  // One id per registerAnchorFloats call ⇒ one id per paragraph. Floats sharing
  // a paraId (e.g. two side-by-side photos in one paragraph) never displace each
  // other; floats from different paragraphs do (de-facto overlap avoidance).
  const paraId = state.floatParaSeq++;
  // `word-page-level-float-prescan`
  const prescanned = state.pageAnchorPrescanned?.has(para) ?? false;
  for (const run of para.runs) {
    if (run.type === 'image') {
      const img = run;
      if (prescanned && isPageLevelWrapFloat(img)) continue;
      registerImageFloat(img, state, paragraphAnchorY, paraId);
    } else if (run.type === 'chart') {
      const chart = run;
      if (prescanned && isPageLevelWrapFloat(chart)) continue;
      registerChartFloat(chart, state, paragraphAnchorY, paraId);
    } else if (run.type === 'shape') {
      const shp = run;
      if (prescanned && isPageLevelWrapFloat(shp)) continue;
      registerShapeFloat(shp, state, paragraphAnchorY, paraId);
    }
  }
}

/** Pre-scan upcoming body elements at a page-start moment and register any
 *  page-level (positionV relativeFrom ∈ {page, margin, *Margin, column})
 *  wrap floats they carry. Mirrors Word's layout order: page-level floats are
 *  positioned as soon as the page is opened, so paragraphs that PRECEDE the
 *  anchoring paragraph in source order on the same page wrap around them
 *  (ECMA-376 §20.4.3.2/§20.4.3.5 + §20.4.2.16/.17). Each pre-registered
 *  paragraph is recorded in `state.pageAnchorPrescanned` so the main flow's
 *  {@link registerAnchorFloats} skips its page-level runs (avoiding a
 *  duplicate FloatRect) while still registering its
 *  paragraph-local floats normally.
 *
 *  Bounds: the scan stops at the next forced page boundary that the
 *  paginator/renderer is guaranteed to honor — an explicit `pageBreak`
 *  (§17.18.79 / §17.3.1.20) or a non-continuous `sectionBreak`. Content
 *  overflow may still push paragraphs to later pages mid-scan; the
 *  paginator's `newPage()` resets the float set wholesale, so those
 *  paragraphs get re-pre-scanned on the next page. (Same idempotent flow as
 *  the existing `registerAnchorFloats` post-newPage re-call at the split-
 *  relocation site.) */
function preRegisterPageFloats(
  body: readonly AnchorScanBlock[],
  startIdx: number,
  state: AnchorFloatRegistrationState,
): void {
  if (!state.pageAnchorPrescanned) state.pageAnchorPrescanned = new Set();
  for (let j = startIdx; j < body.length; j++) {
    const el = body[j];
    if (!el) continue;
    if (el.type === 'pageBreak') break;
    if (el.type === 'sectionBreak') {
      const sb = el as unknown as { kind?: string };
      if (sb.kind && sb.kind !== 'continuous') break;
      continue;
    }
    if (el.type !== 'paragraph') continue;
    const para = el;
    // Skip if already pre-registered (renderer may call this once per page;
    // paginator may re-call after newPage(), but newPage clears the set).
    if (state.pageAnchorPrescanned.has(para)) continue;
    let hasPageLevel = false;
    for (const run of para.runs) {
      if (run.type === 'image') {
        if (isPageLevelWrapFloat(run)) { hasPageLevel = true; break; }
      } else if (run.type === 'chart') {
        if (isPageLevelWrapFloat(run)) { hasPageLevel = true; break; }
      } else if (run.type === 'shape') {
        if (isPageLevelWrapFloat(run)) { hasPageLevel = true; break; }
      }
    }
    if (!hasPageLevel) continue;
    // Register only the page-level floats from this paragraph. paraY=0 is safe
    // because resolveAnchorY ignores it for page-level relativeFrom containers
    // (anchor-geometry.ts §20.4.3.x). Allocate a fresh paraId so overlap
    // avoidance treats these like any other anchor-paragraph float.
    const paraId = state.floatParaSeq++;
    for (const run of para.runs) {
      if (run.type === 'image') {
        const img = run;
        if (!isPageLevelWrapFloat(img)) continue;
        registerImageFloat(img, state, 0, paraId);
      } else if (run.type === 'chart') {
        const chart = run;
        if (!isPageLevelWrapFloat(chart)) continue;
        registerChartFloat(chart, state, 0, paraId);
      } else if (run.type === 'shape') {
        const shp = run;
        if (!isPageLevelWrapFloat(shp)) continue;
        registerShapeFloat(shp, state, 0, paraId);
      }
    }
    state.pageAnchorPrescanned.add(para);
  }
}

/** Reserve the float-exclusion rect for one anchored wrap-image. Retained paint
 * owns the bitmap drawing. */
function registerImageFloat(
  img: DeepReadonly<ImageRun>,
  state: AnchorFloatRegistrationState,
  paragraphAnchorY: number,
  paraId: number,
): void {
  if (!img.anchor) return;
  if (!isWrapFloat(img.wrapMode)) return;

  const mode: 'square' | 'topAndBottom' =
    img.wrapMode === 'topAndBottom' ? 'topAndBottom' : 'square';

  // Paragraph-relative wrap floats anchor at the pre-spaceBefore paragraph top
  // (paragraphAnchorY), per ECMA-376 §20.4.3.5 — identical to wrapNone images.
  const box = resolveAnchorBox(img, state, paragraphAnchorY);
  const { w, h, dl, dr, dt, db } = box;

  // Overlap avoidance. Spec-mandated part: allowOverlap="false" (ECMA-376
  // §20.4.2.3) REQUIRES repositioning to prevent overlap; "true"/omitted only
  // permits overlap. Default true per §20.4.2.3.
  // Implementation-defined heuristic with no ECMA-376 basis:
  // displacing the later document-order float, the "other paragraphs only"
  // gate under allowOverlap=true, and the right-then-down re-seat using dist
  // padding as the float-to-float gap. See layout/floats.ts.
  const allowOverlap = img.allowOverlap ?? true;
  const key = anchoredImageCollisionKey(img.imagePath, img.colorReplaceFrom ?? undefined, img.duotone);
  pushFloatRect(state, {
    x: box.x,
    y: box.y,
    w, h, dl, dr, dt, db,
    kind: 'shape', // DrawingML anchor (§20.4.2.3); not a floating table.
    mode,
    side: img.wrapSide ?? 'bothSides',
    imageKey: key,
    paraId,
    avoidOverlap: true,
    allowOverlap,
  });
}

/** Reserve the float-exclusion rect for one anchored wrap-chart
 *  (ECMA-376 §20.4.2.3/.16/.17). Retained paint owns chart drawing. */
function registerChartFloat(
  chart: DeepReadonly<Omit<ChartRun, 'chart'>>,
  state: AnchorFloatRegistrationState,
  paragraphAnchorY: number,
  paraId: number,
): void {
  if (!chart.anchor || !isWrapFloat(chart.wrapMode)) return;

  const box = resolveAnchorBox(chart, state, paragraphAnchorY);
  const { w, h, dl, dr, dt, db } = box;
  if (w <= 0 || h <= 0) return;

  pushFloatRect(state, {
    x: box.x,
    y: box.y,
    w, h, dl, dr, dt, db,
    kind: 'shape',
    mode: chart.wrapMode === 'topAndBottom' ? 'topAndBottom' : 'square',
    side: chart.wrapSide ?? 'bothSides',
    allowOverlap: chart.allowOverlap ?? true,
    avoidOverlap: true,
    paraId,
    imageKey: '',
  });
}

/** Reserve the float-exclusion rect for one anchored wrap shape. Retained paint
 *  owns the drawing, so this only pushes an already-represented FloatRect. */
function registerShapeFloat(
  shape: DeepReadonly<ShapeRun>,
  state: AnchorFloatRegistrationState,
  paragraphAnchorY: number,
  paraId: number,
): void {
  if (!isWrapFloat(shape.wrapMode)) return;

  // Match resolveShapeBox's paragraphTopPt convention. resolveAnchorY reads
  // paragraphTopPt only for relativeFrom="paragraph"/"line" (anchorYFromPara);
  // wrap floats anchor at the pre-spaceBefore paragraph top (§20.4.3.5),
  // identical to the image path (resolveAnchorBox uses paragraphAnchorY there).
  const { x, y, w, h } = resolveShapeBox(shape, state, paragraphAnchorY);
  // A degenerate (zero/negative-area) box reserves no exclusion band.
  if (w <= 0 || h <= 0) return;

  const mode: 'square' | 'topAndBottom' =
    shape.wrapMode === 'topAndBottom' ? 'topAndBottom' : 'square';

  const physicalDist = {
    dl: shape.distLeft ?? 0,
    dr: shape.distRight ?? 0,
    dt: shape.distTop ?? 0,
    db: shape.distBottom ?? 0,
  };
  // §17.6.20 — on a vertical page the box above is the LOGICAL projection of the
  // physically-resolved shape (resolveShapeBox), so rotate the dist* labels one
  // quarter-turn with it, exactly like the image path (resolveAnchorBox).
  const { dl, dr, dt, db } = state.verticalPhys
    ? physicalDistToLogical(state.verticalPhys, physicalDist)
    : physicalDist;

  // Overlap avoidance, kept consistent with the image path. Shapes carry no
  // parsed allowOverlap field; the spec default is true (§20.4.2.3), so
  // same-paragraph floats never displace each other and a lone shape is a no-op
  // here — but running it keeps multi-float behavior identical to images.
  pushFloatRect(state, {
    x, y, w, h, dl, dr, dt, db,
    kind: 'shape', // DrawingML wp:anchor shape (§20.4.2.3); not a floating table.
    mode,
    side: shape.wrapSide ?? 'bothSides',
    imageKey: '',
    paraId,
    avoidOverlap: true,
    allowOverlap: true,
  });
}

/** Effective cell margins (pt). Per-cell `<w:tcMar>` overrides (ECMA-376
 *  §17.4.42) take precedence per edge over the table-level `<w:tblCellMar>`
 *  default (§17.4.41). A résumé template, for example, gives one cell a larger
 *  top margin to add space above its content. */
function effCellMargins(
  cell: TableLayoutSource['rows'][number]['cells'][number],
  table: TableLayoutSource,
): { top: number; bottom: number; left: number; right: number } {
  return {
    top: cell.marginTop ?? table.cellMarginTop,
    bottom: cell.marginBottom ?? table.cellMarginBottom,
    left: cell.marginLeft ?? table.cellMarginLeft,
    right: cell.marginRight ?? table.cellMarginRight,
  };
}

// ───────────────────────────────────────────────────────────────────────────
// ECMA-376 §17.6.5 docGrid CHARACTER grid (字詰め). When the section's docGrid
// `type` is "linesAndChars" AND a `charSpace` is declared, every character gains
// a fixed spacing delta
//   Δpt = charSpace / 4096   in FLAT POINTS (NEGATIVE = tighter)
// that is INDEPENDENT of font size — it is added to the glyph's MEASURED advance
// (≈1em for full-width EA glyphs), NOT scaled by it. (`gridCharDeltaPx` returns
// exactly `charSpacePt * scale` = charSpace/4096 pt in px; it does not multiply
// by the font size.)
//
// ── The single advance model (measure == draw) ──────────────────────────────
// To make line-break MEASUREMENT and the draw ADVANCE provably identical, the
// grid delta enters in exactly ONE way: as a per-code-point spacing selected by
// the retained grid kind. `gridSegDeltaPx` returns the total delta a segment's
// box gains (`len × Δpx` for every `linesAndChars` segment),
// and `segAdvanceWidth` folds it into the run's complete advance together with
// §17.3.2.43 `w:w` and §17.3.2.35 `w:spacing`. BOTH the layout's `measuredWidth`
// and every draw path derive the segment's advance from this SAME quantity:
//   • non-justified draw walks the glyphs via `justifiedPiecePositions(cps,
//     [1..n-1], perGap=0, measure, letterSpacingPx=Δ)`, whose final glyph lands
//     at `measure(whole) + n·Δ` = the box edge;
//   • justified draw reuses the EXISTING `justifiedPiecePositions` path with the
//     same `letterSpacingPx = Δ`, so its box edge is `measure(whole) + n·Δ +
//     nGaps·perGap` = `measuredWidth + internalStretch`.
// Because both come from `measure(prefix) + (cps before)·Δ`, draw never diverges
// from `measuredWidth` by construction — there is no separate per-glyph sum to
// drift against the whole-string measure (約物半角 contextual collapse stays
// honoured). See packages/core/src/text/justify-positions.ts.

  // Keep the canonical layout-runtime transport explicit. Regional glyph
  // selection itself belongs to the text service and is applied only to Han.
  void cjkFallback;
  const kernel = buildConcreteBodyLayoutKernel(concreteBodyKernelContext);
  return Object.freeze({
    kernel,
    internals: Object.freeze({
      resolveColumnWidths: (table: TableLayoutSource, widthPt: number, state: BodyMeasurementContext): number[] =>
        [...resolveColumnWidths(table, widthPt, state).widthsPt],
      resolveAnchorBox: __test_resolveAnchorBox,
      resolveShapeBox: __test_resolveShapeBox,
      physicalLayoutSection: __test_physicalLayoutSection,
      verticalLayoutSection: __test_verticalLayoutSection,
      preRegisterPageFloats: __test_preRegisterPageFloats,
    }),
  });
}

/** Whether a wrap exclusion overlaps the empty mark's grid line cell. */
function markLineWrapped(
  layout: ParagraphLayout,
  measured: Readonly<{ contentStartYPt: number; contentEndYPt: number }>,
): boolean {
  return layout.exclusions.length > 0 && wordGridLeadingWrapExclusionOverlaps(
    layout, measured.contentStartYPt, measured.contentEndYPt,
  );
}
