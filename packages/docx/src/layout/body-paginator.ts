import { finalViewLayout } from './authored-locations.js';
import { translateTableLayout } from './retained-geometry-translation.js';
import { bodiesAtStoryTables } from './story-table-attempts.js';
import { scaleInternalLimit } from '@silurus/ooxml-core/worker';
import { layoutLimitScaleOf } from './runtime-state.js';
import {
  NoteOverflowPolicy, NoteOverflowRecoveryRequired, attachNoteOverflowPolicy,
  noteOverflowPolicyOf, noteOverflowAllowed,
} from './note-overflow-policy.js';
import { NoteRecoveryProgress, noteSourceAdvanced } from './note-recovery-progress.js';
import { bodyLayoutPageLimit } from './resource-budgets.js';
import { DEFAULT_DOCX_COMPAT_PROFILE, withoutFloatMoves, type HeaderFooterDisplayedExtentMode } from './compat-profile.js';
import type { SectionLayoutContext } from '../layout-context.js';
import type {
  BodyLayoutInput,
  BodyParagraphSourceInput,
  BodySectionLayoutInput,
  TableTextDistances,
} from './body-layout-input.js';
import type {
  AcquiredTableBlock,
  AcquiredParagraphBlock,
  BodyAcquisitionLocation,
  BodyLayoutSession,
  BodyParagraphAcquisitionInput,
  BodyTableContinuationCursor,
  CarriedHostAnchor,
  UprightDrawingPin,
  FrameCarryObservation,
  PageAnchorPrescanInput,
  StoryLayoutAcquisitionInput,
} from './body-layout-kernel.js';
import { NoteCapacityExceededError, noteBandKey } from './body-layout-kernel.js';
import { FlowCapacityExceededError } from './flow.js';
import { tableCellBlockPlacement } from './table-cell-placement.js';
import { PendingNoteQueue, type PendingNoteQueueSnapshot } from './pending-note-queue.js';
import {
  uprightDrawingFrames,
  uprightPrecedingDrawings,
  uprightRectsShareArea,
  uprightFootnoteBandInlineSpan,
  uprightRegistrationTableBox,
  type UprightBlockRegistration,
} from './upright-block-index.js';
import {
  WORD_FOOTNOTED_LINE_KEPT,
  WORD_ROW_FOOTNOTE_START,
  WORD_UPRIGHT_TABLE_LEAST_ROOM_BELOW_NO_GRID_PT,
  WORD_UPRIGHT_TABLE_LEAST_ROOM_BELOW_PT,
} from './table-compatibility.js';
import { NoteStack } from './note-stack.js';
import { PageNoteController, PageNoteReplay } from './page-note-controller.js';
import { acquireNoteColumnPartition as acquireNoteColumnPartitionBase, destinationOwnedNote,
  type ContinuationNoticeChoice } from './note-column-acquisition.js';
import { balancePageNoteArea, flowPageNoteArea, type PageNoteSource, type PageNoteFlow } from './page-note-area.js';
import { createFloatLineBandPredicate, type FloatRect } from './float-wrap.js';
import {
  commitPageFlowTransition,
  recordPageBreakContent,
  createBodyPaginationState,
  createCanonicalPageDraft,
  addPageFootnoteReserves,
  setBodyFootnoteReserve,
  setBodyBalanceTarget,
  type BodyPageTransitionFactory,
  type BodyPaginationState,
  type CanonicalPageDraft,
} from './body-pagination.js';
import { assertAndDeepFreezeDocumentLayoutSteps } from './invariants.js';
import { atMostWithinLayoutPrecision } from './layout-precision.js';
import {
  bodyLayoutKernelOf,
  layoutSourceStoreOf,
  layoutViewServices,
  createFieldAcquisitionServicesView,
  fieldAcquisitionContextOf,
  createParagraphAcquisitionCacheServicesView,
} from './runtime-state.js';
import { sectionPhysicalPageExtent, withPageBackground } from './page-background.js';
import {
  accumulatePagePaintNode,
  accumulatePageSectionRegion,
  bodyFlowDomainId,
  createParityBlankLayoutPage,
  finalizePageBookmarkStarts,
  finalizeLayoutPage,
  type PageSectionRegionInput,
} from './page-factory.js';
import {
  projectBodyOccurrence,
  projectedNestedOccurrenceId,
} from './occurrence-projection.js';
import {
  advanceColumnOrPage,
  advanceToPage,
  applyAuthoredBreak,
  beginSection,
  createPageFlowState,
  followingColumnIndex,
  placeFlowNode,
  type PageFlowState,
} from './paginator.js';

import {
  createPageFlowSectionContext,
  effectiveHeaderFooterInlineMargins,
  physicalSectionGeometry,
  resolveSectionContextForPage,
  sectionBodyInsetPt,
} from './context.js';
import {
  sectionWritingMode,
  transformRect,
  uprightPhysicalExtent,
} from './coordinate-space.js';
import {
  selectParagraphFragment,
  type ParagraphFragmentCursor,
} from './paragraph-pagination.js';
import {
  anchorKeysId,
  anchorLineDeferralApplies,
  anchorLineFloor,
  anchorLineFloorKey,
  anchorLineDeferralKey,
  anchorLineIndexOf,
  hostFloatBottomMarginPlan,
  anchorLineDeferralsIdentity,
  createAnchorLineDeferralProof,
  pageOwnedAnchorKeysByLine,
  serializeAnchorInput,
  type AnchorLineDeferralContext,
  type AnchorLineDeferrals,
  type AnchorLineDeferralProof,
  type HostFloatBottomMarginPlan,
  type PageAnchorInputEvent,
} from './anchor-line-deferral.js';
import { anchorAxisOwnership } from './anchor-resolved-geometry.js';
import {
  engineContinuation,
  paragraphContinuingPrefixAdvancesPt,
  sliceParagraphLayout,
} from './paragraph-slice.js';
import { unionLayoutRects } from './rect-union.js';
import { FLOAT_OVERLAP_EPS } from '../float-layout.js';
import {
  createFootnotePartitioner,
  moveContinuationNotice,
  type ContinuationNoticeProvider,
  type FootnotePartition,
  type FootnotePartitionExtent,
  type FootnoteCursor,
} from './footnote-fragmentation.js';
import { noteSeparatorOccurrence } from './reserved-note-separators.js';
import { contextualSpacingDropsAfter, paragraphGapAdjustment, paragraphGapFoldOf, paragraphGapPt } from './paragraph-spacing.js';
import {
  createFootnoteNumberingPagination,
  type FootnoteNumberingFeedback,
  endnoteIdsInRetainedSlice,
  footnoteIdsInRetainedLines,
  footnoteIdsInRetainedSlice,
  firstLineExtentPt,
  footnoteReferenceLineExtents,
} from './note-reference-ownership.js';
import { exactRetainedColumnBalanceTarget } from './column-balance-frontier.js';
import { composeCanonicalSectionFlow } from './section-flow-composition.js';
import type { BodyFlowAllocation } from './section-flow-composition.js';
import { attachTrackChangeBars } from './track-changes.js';
import {
  isFirstSectionOwnedPage,
  sectionContentFirstAppearancePageIndices,
} from './section-page-identity.js';
import {
  regionRetainedSpaceAfterPt,
  wordFinalParagraphAdmissionExtentPt,
  wordGridLineAdmissionExtentPt,
  wordVerticalRlFinalLineAdmissionExtentPt,
  wordParagraphFootnoteMayContinue,
  wordFootnoteLookaheadBoundary,
  wordEmptyKeepNextBridgesSuccessor,
  wordFlowNeutralPreBreakAnchorParagraph,
  wordPreBreakHostAnchorExtentPt,
  wordPreBreakInlineDrawingResource,
  wordPerColumnFootnoteBandsApply,
  wordContinuousSectionMayShareFootnotePage,
  wordPageSectionDrainsFootnoteTails,
  startsOnNewPage,
} from './body-pagination-compatibility.js';
import {
  wordContinuousSectionRestartDisplayNumber,
  wordTrailingEmptyMarkAdmissionAllowancePt,
  headerFooterDisplayedExtentPt,
  headerFooterReservesDisplayedPart,
} from './section-compatibility.js';
import {
  bodyOccurrenceKey,
  bodyRootFloatingTablePlacementKey,
  sourceKey,
  tableFragmentStartKey,
} from './source-key.js';
import {
  convergeHeaderFooterReserveSteps,
  DEFAULT_RESERVE_PASS_LIMIT,
  headerStoryBodyReserveExtentPt,
  headerFooterOverflowReservePt,
  type PageStoryDrawingExclusion,
  type PageStoryTableExclusion,
  reservedBodyInterval,
  selectedHeaderFooterStory,
  type HeaderFooterReserve,
  type ReservedBodyInterval,
} from './header-footer-reserve.js';
import type { LayoutOptions } from './options.js';
import type {
  BodyFlowRegistryDeltaPt,
  DeepReadonly,
  DocumentLayout,
  LayoutDiagnostic,
  LayoutPage,
  LayoutRect,
  LayoutServices,
  NoteLayout,
  NoteSeparatorLayout,
  PaintNode,
  ParagraphLayout,
  SourceRef,
  StoryLayout,
  TableLayout,
  WritingMode,
} from './types.js';
import { createPageLayers, pageLayerNodes, type PageLayerNode } from './page-graph.js';
import {
  translateNoteLayout,
  translateStoryLayout,
} from './stories.js';
import { LayoutInvariantError } from './diagnostics.js';
import {
  ExactConvergenceError,
  convergeExactStateSteps,
} from './convergence.js';
import { paginationFieldPageContexts } from './pagination-fields.js';
import { createPageReferences, createStyleReferences, storyReferencesOf } from './reference-fields.js';
import type { ReferenceResults } from './runtime-state.js';
import { solveExactTranslation } from './story-page-frames.js';

// Resource governance independent of compatibility thresholds: each physical
// page retains flow/paint state. Bound adversarial page generation globally.
// The full-note acquisition and paginator share one physical-page budget.

// Retain only a small recent exact-state window, as in the reserve solve.
// This is a retention bound, not a pass limit: independent section openings
// can each require an observation. The physical-page ceiling and shared hard
// acquisition ledger bound work even for cycles longer than this window.
const MAX_OPENED_RESERVE_IDENTITIES = 16;

/** Where the layout of a page is taken up again. */
type PageEntryResume = Readonly<{ entryIndex: number }> & (
  | Readonly<{ kind: 'entry' }>
  | Readonly<{ kind: 'paragraph'; cursor: ParagraphFragmentCursor | null; suppressBefore: boolean }>
  | Readonly<{ kind: 'table'; cursor: BodyTableContinuationCursor | undefined }>
);

/** Far below any distance that layout tells apart, far above its rounding. */
const TOUCHING_LINE_INSET_PT = 1e-6;

/** A paragraph of the live page that the layout can be repeated from. */
type FlowMark = Readonly<{
  /** Its top-level body index. */
  sourceIndex: number;
  keepNext: boolean;
  restore: () => PageEntryResume;
}>;

/** The live page is laid out again, from its start or from `mark`, with a
 * changed set of tables placed ahead of the flow
 * (`word-vertical-section-upright-block-table`,
 * `word-text-table-earlier-line-push`), or with a run of kept paragraphs
 * that moves whole (`word-keep-next-split`). */
class PinnedTablePageReplay extends Error {
  constructor(readonly mark?: FlowMark) {
    super('Pinned table page replay');
    this.name = 'PinnedTablePageReplay';
  }
}

/** An actual empty page opening supplied new reserve observations, but the
 * body could not advance in that geometry. Retry the same reserve iteration
 * with these observations, rather than opening an unbounded run of empty pages.
 * This is a convergence signal, never a speculative fit or a copied note plan. */
class OpenedPageReserveObservation extends Error {
  constructor(readonly reserves: readonly HeaderFooterReserve[]) {
    super('An empty opened page requires reserve observation before continuing');
  }
}

class FootnoteAdmissionOverflowError extends Error {
  readonly code = 'FOOTNOTE_RESERVE_EXCEEDS_FRESH_PAGE' as const;

  constructor(
    readonly reservePt: number,
    readonly admissionChargePt: number,
    readonly freshPageExtentPt: number,
  ) {
    super(
      'Body footnote admission cannot fit a fresh physical page '
      + `(reserve: ${reservePt}, charge: ${admissionChargePt}, `
      + `fresh page: ${freshPageExtentPt})`,
    );
    this.name = 'FootnoteAdmissionOverflowError';
  }
}

interface BodyBalanceTarget {
  readonly pageIndex: number;
  readonly targetPt: number;
}

type BodyBalancePlan = ReadonlyMap<string, BodyBalanceTarget>;

function nestedStoryDiagnostics(
  node: PaintNode,
  visited: WeakSet<object>,
): readonly LayoutDiagnostic[] {
  if (visited.has(node)) return [];
  visited.add(node);
  const own = node.diagnostics ?? [];
  if (node.kind === 'paragraph') {
    return [
      ...own,
      ...node.drawings.flatMap((drawing) => nestedStoryDiagnostics(drawing, visited)),
      ...node.textBoxes.flatMap((textBox) => nestedStoryDiagnostics(textBox, visited)),
    ];
  }
  if (node.kind === 'table') {
    return [
      ...own,
      ...node.rows.flatMap((row) => row.cells.flatMap((cell) =>
        cell.blocks.flatMap((block) => nestedStoryDiagnostics(block.layout, visited)))),
      ...(node.floatingTables ?? []).flatMap((placement) =>
        nestedStoryDiagnostics(placement.child, visited)),
      ...(node.resolvedFloatingTables ?? []).flatMap((placement) =>
        nestedStoryDiagnostics(placement.child, visited)),
    ];
  }
  if (node.kind === 'textbox' || node.kind === 'note') {
    return [
      ...own,
      ...node.story.diagnostics,
      ...node.story.blocks.flatMap((block) => nestedStoryDiagnostics(block, visited)),
    ];
  }
  return own;
}

/** The inline room a footnote band is laid out in, in place of its
 * column's (uprightFootnoteBandInlineSpan). */
type FootnoteInlineSpan = Readonly<{ xPt: number; widthPt: number }>;

/** Notes already planned for the fragment being admitted (not committed). */
type PendingFootnotes = Readonly<{
  ids: Pick<ReadonlySet<string>, 'has' | 'size'>;
  carriesNotice: boolean;
  /** The notes asked for belong to a reference that must stay with these. */
  joinsUnit?: boolean;
}>;

const NO_FOOTNOTE_ADMISSION = Object.freeze({
  ids: Object.freeze([]) as readonly string[],
  layouts: Object.freeze([]) as readonly NoteLayout[],
  continuations: Object.freeze([]) as readonly Readonly<{ id: string; cursor: FootnoteCursor | null }>[],
  reservePt: 0,
});

const NO_PENDING_FOOTNOTES: PendingFootnotes =
  Object.freeze({ ids: new Set<string>(), carriesNotice: false });

/**
 * Smallest fragment end at or after `lineEnd` that ECMA-376 §17.3.1.44
 * widow/orphan control accepts for a fragment of `total` remaining lines,
 * mirroring the selector's `adjustForWidowOrphan`: a lone first line is an
 * orphan and a selection that leaves exactly one line is a widow.
 */
function widowLegalLineEnd(lineEnd: number, total: number): number {
  for (let end = lineEnd; end < total; end += 1) {
    const orphan = end === 1;
    const widow = total - end === 1 && end >= 2;
    if (!orphan && !widow) return end;
  }
  return total;
}

function assertFreshPageFootnoteAdmission(
  reservePt: number,
  admissionChargePt: number,
  freshPageExtentPt: number,
): void {
  if (reservePt > 0 && !atMostWithinLayoutPrecision(admissionChargePt, freshPageExtentPt)) {
    throw new FootnoteAdmissionOverflowError(
      reservePt,
      admissionChargePt,
      freshPageExtentPt,
    );
  }
}

function nestedFloatingOccurrenceIds(layout: TableLayout): ReadonlySet<string> {
  const ids = new Set<string>();
  const visit = (table: TableLayout) => {
    for (const resolved of table.resolvedFloatingTables ?? []) {
      ids.add(resolved.occurrenceId);
      visit(resolved.child);
    }
  };
  visit(layout);
  return ids;
}

function bindTableFlowRegistryDeltaToAcceptedOccurrence(
  delta: BodyFlowRegistryDeltaPt,
  layout: TableLayout,
  ownerOccurrenceId: string,
): BodyFlowRegistryDeltaPt {
  if (!delta.floats) {
    throw new Error('Accepted floating table omitted its float registry delta');
  }
  const nestedIds = nestedFloatingOccurrenceIds(layout);
  return Object.freeze({
    ...delta,
    floats: Object.freeze({
      ...delta.floats,
      entries: Object.freeze(delta.floats.entries.map((entry) => {
        const occurrenceId = nestedIds.has(entry.occurrenceId)
          ? projectedNestedOccurrenceId(ownerOccurrenceId, entry.occurrenceId)
          : layout.ordinaryFlow
            ? null
            : ownerOccurrenceId;
        if (occurrenceId === null) return entry;
        return Object.freeze({ ...entry, occurrenceId, exclusionId: occurrenceId });
      })),
    }),
  });
}

function paragraphFlowRegistryDeltaForAcceptedFragment(
  delta: BodyFlowRegistryDeltaPt,
  fragment: ParagraphLayout,
): BodyFlowRegistryDeltaPt | null {
  const acceptedAnchorOccurrenceIds = new Set(fragment.drawings.flatMap((drawing) => {
    const occurrenceId = drawing.anchorLayer?.acquisitionOccurrenceId
      ?? drawing.anchorLayer?.occurrenceId;
    return occurrenceId === undefined ? [] : [occurrenceId];
  }));
  const floatEntries = delta.floats?.entries.filter((entry) =>
    acceptedAnchorOccurrenceIds.has(entry.occurrenceId)) ?? [];
  const collisionEntries = delta.drawingCollisions?.entries.filter((entry) =>
    acceptedAnchorOccurrenceIds.has(entry.occurrenceId)) ?? [];
  if (floatEntries.length === 0 && collisionEntries.length === 0) return null;
  return Object.freeze({
    ...(delta.floats && floatEntries.length > 0 ? {
      floats: Object.freeze({
        ...delta.floats,
        entries: Object.freeze(floatEntries),
        nextParagraphId: delta.floats.baseNextParagraphId + floatEntries.length,
      }),
    } : {}),
    ...(delta.drawingCollisions && collisionEntries.length > 0 ? {
      drawingCollisions: Object.freeze({
        ...delta.drawingCollisions,
        entries: Object.freeze(collisionEntries),
      }),
    } : {}),
  });
}

function ownerMap(input: BodyLayoutInput): Map<string, BodySectionLayoutInput> {
  const owners = new Map([[input.initialSection.sectionOccurrenceId, input.initialSection]]);
  for (let entryIndex = 0; entryIndex < input.sequence.length; entryIndex += 1) {
    const entry = input.sequence[entryIndex]!;
    if (entry.kind === 'begin-section') owners.set(entry.section.sectionOccurrenceId, entry.section);
  }
  return owners;
}

function sectionContextForPage(owner: BodySectionLayoutInput, pageIndex: number) {
  return resolveSectionContextForPage(owner.context as SectionLayoutContext, owner.pageLayout, pageIndex);
}

/** The section frame a horizontal page's header and footer stories are laid
 * out in. Under two-page imposition their inline extent can differ from the
 * body's (`word-two-page-sheet-imposition`); otherwise it is the page section. */
function headerFooterStorySection(
  owner: BodySectionLayoutInput,
  pageIndex: number,
  section: DeepReadonly<SectionLayoutContext>,
): DeepReadonly<SectionLayoutContext> {
  const margins = effectiveHeaderFooterInlineMargins(owner.pageLayout, pageIndex);
  const { geometry } = section;
  if (margins.marginLeft === geometry.marginLeft && margins.marginRight === geometry.marginRight) {
    return section;
  }
  const storyGeometry = Object.freeze({ ...geometry, ...margins });
  return Object.freeze({
    ...section,
    geometry: storyGeometry,
    columns: Object.freeze([Object.freeze({
      xPt: Math.abs(storyGeometry.marginLeft),
      wPt: Math.max(
        0,
        storyGeometry.pageWidth - Math.abs(storyGeometry.marginLeft) - Math.abs(storyGeometry.marginRight),
      ),
    })]),
  });
}

function flowSection(owner: BodySectionLayoutInput, pageIndex: number) {
  const context = sectionContextForPage(owner, pageIndex);
  return createPageFlowSectionContext({
    sectionOccurrenceId: owner.sectionOccurrenceId,
    geometry: context.geometry,
    columns: context.columns,
    textDirection: context.textDirection,
    ...(context.sectionFlow ? { sectionFlow: context.sectionFlow } : {}),
    sectionBidi: context.sectionBidi === true,
    grid: context.grid,
  });
}

function pageRegion(
  owner: BodySectionLayoutInput,
  pageIndex: number,
  interval: ReservedBodyInterval,
  blockStartPt = interval.blockStartPt,
  columnIndexes: readonly number[] = sectionContextForPage(owner, pageIndex)
    .columns.map((_, index) => index),
  sectionStart = false,
): PageSectionRegionInput {
  const context = sectionContextForPage(owner, pageIndex);
  return Object.freeze({
    id: `page:${pageIndex}:section:${encodeURIComponent(owner.sectionOccurrenceId)}`,
    sectionOccurrenceId: owner.sectionOccurrenceId,
    section: context,
    pageBorders: owner.pageBordersAuthored ? owner.pageBorders : null,
    writingMode: sectionWritingMode(context),
    blockStartPt,
    blockEndPt: interval.blockEndPt,
    columnFlowDirection: context.sectionBidi === true ? 'rtl' : 'ltr',
    columnIndexes: Object.freeze([...columnIndexes]),
    columns: Object.freeze(columnIndexes.map((columnIndex) => {
      const column = context.columns[columnIndex];
      if (!column) throw new Error('Missing authored section column');
      return Object.freeze({
        inlineStartPt: column.xPt,
        inlineExtentPt: column.wPt,
      });
    })),
    ...(sectionStart && owner.openingBookmarks ? { openingBookmarks: owner.openingBookmarks } : {}),
  });
}

function physicalPage(
  section: DeepReadonly<SectionLayoutContext>,
  interval: ReservedBodyInterval,
) {
  const writingMode = sectionWritingMode(section);
  const extent = sectionPhysicalPageExtent(section);
  if (writingMode !== 'horizontal-tb') {
    return Object.freeze({
      ...extent,
      contentTopPt: 0,
      contentBottomPt: extent.heightPt,
    });
  }
  return Object.freeze({
    ...extent,
    contentTopPt: interval.blockStartPt,
    contentBottomPt: interval.blockEndPt,
  });
}

function pageBodyInterval(
  owner: BodySectionLayoutInput,
  pageIndex: number,
  reserve: HeaderFooterReserve,
): ReservedBodyInterval {
  return reservedBodyInterval(sectionContextForPage(owner, pageIndex).geometry, reserve);
}

function openDraft(
  owner: BodySectionLayoutInput,
  pageIndex: number,
  interval: ReservedBodyInterval,
  sectionStart = false,
): CanonicalPageDraft {
  const context = sectionContextForPage(owner, pageIndex);
  return createCanonicalPageDraft({
    kind: 'content', pageIndex,
    physicalPage: physicalPage(context, interval),
    sectionOccurrenceId: owner.sectionOccurrenceId,
    section: context,
    region: pageRegion(owner, pageIndex, interval, undefined, undefined, sectionStart),
  });
}

/**
 * WORD_STORY_NARROWED_BAND_ROW_FIRST_UNIT: whether the flow is at the start
 * of a physical page whose own header or footer narrows the body band.
 *
 * Every answer is read from the physical page, never from the section the
 * flow is in, which can change within a page (a continuous or nextColumn
 * section start, also one after another, or one whose paragraph mark is
 * hidden):
 * - the page start: nothing is placed on the page, the cursor is at the
 *   start of its body band, and the flow is in the first column the page
 *   populates. The page's section regions are the record of the columns:
 *   each section start on the page appends one, and a new page starts the
 *   list again. Every region owns all the columns of its section (a
 *   nextColumn start owns only the later ones), and the flow is in the
 *   first populated column of the active one, so no column break and no
 *   nextColumn start has left an earlier column empty. No inline position
 *   is compared;
 * - the narrowing: the page's body band (PageFlowState.pageContent*, set
 *   when the page opens from the reserve of the header and footer the page
 *   shows, titlePg and even/odd selection included, and kept by every
 *   same-page section start) is compared with the margins of the section
 *   that owns the page, whose geometry that band was reserved in. A section
 *   that starts on the page with other margins or stories changes neither.
 */
function storyNarrowedPageStart(state: BodyPaginationState): boolean {
  const page = state.pages.at(-1);
  if (!page || page.kind !== 'content' || !pageStartInFirstColumn(state)) return false;
  return storyNarrowsBodyInterval(
    page.accumulator.section, state.flow.pageContentStartBlockPt, state.flow.pageContentEndBlockPt,
  );
}

/** The page-start part of storyNarrowedPageStart. */
function pageStartInFirstColumn(state: BodyPaginationState): boolean {
  const page = state.pages.at(-1);
  if (!page || page.kind !== 'content' || state.flow.pageHasContent) return false;
  const regions = page.accumulator.sectionRegions;
  const active = regions.at(-1);
  if (!active || regions.some((region) => region.columnIndexes !== undefined
    && region.columnIndexes.length !== region.section.columns.length)) return false;
  const activeColumns = active.columnIndexes ?? active.section.columns.map((_, index) => index);
  if ((active.columnFlowDirection === 'rtl' ? activeColumns.at(-1) : activeColumns[0])
    !== state.flow.columnIndex) return false;
  return Math.abs(state.flow.cursorBlockPt - state.flow.pageContentStartBlockPt) <= 1e-6;
}

/** The narrowing part of storyNarrowedPageStart: a positive body interval
 * narrower than the margins of the section that owns the page. */
function storyNarrowsBodyInterval(owner: SectionLayoutContext, bandStartPt: number, bandEndPt: number): boolean {
  const marginStartPt = sectionBodyInsetPt(owner.geometry.marginTop);
  const marginEndPt = owner.geometry.pageHeight - sectionBodyInsetPt(owner.geometry.marginBottom);
  const epsilonPt = 1e-6;
  return bandEndPt > bandStartPt
    && (bandStartPt > marginStartPt + epsilonPt || bandEndPt < marginEndPt - epsilonPt);
}

function activeRegion(state: BodyPaginationState): PageSectionRegionInput {
  const page = state.pages.at(-1);
  const region = page?.accumulator.sectionRegions.at(-1);
  if (!page || page.kind !== 'content' || !region) throw new Error('Missing active body region');
  return region;
}

/** Whether the current page holds a section region of more than one column
 * (BodyTableAcquisitionInput.multiColumnPage). */
function pageHasSeveralColumns(state: BodyPaginationState): boolean {
  const page = state.pages.at(-1);
  return page?.kind === 'content' && page.accumulator.holdsMultiColumnSection;
}

/** Whether the flow's column is the last one populated in its region. */
function inLastColumn(state: BodyPaginationState): boolean {
  const region = activeRegion(state);
  const columnIndexes = region.columnIndexes
    ?? region.section.columns.map((_, index) => index);
  return (region.columnFlowDirection === 'rtl' ? columnIndexes[0] : columnIndexes.at(-1))
    === state.flow.columnIndex;
}

function activeBlockEndPt(state: BodyPaginationState): number {
  const region = activeRegion(state);
  const columnIndexes = region.columnIndexes
    ?? region.section.columns.map((_, index) => index);
  const populationOrder = region.columnFlowDirection === 'rtl'
    ? [...columnIndexes].reverse()
    : [...columnIndexes];
  const isLastColumn = populationOrder.at(-1) === state.flow.columnIndex;
  return state.balanceTargetPt === null || isLastColumn
    ? region.blockEndPt
    // WORD_BALANCE_BESIDE_NOTES: the target measures the section's own content.
    // Every reader takes the note area off this end, so it is added here.
    : Math.min(region.blockEndPt, region.blockStartPt + state.balanceTargetPt + state.footnoteReservePt);
}

function acquisitionLocation(state: BodyPaginationState): BodyAcquisitionLocation {
  const region = activeRegion(state);
  const columnIndexes = region.columnIndexes
    ?? region.section.columns.map((_, index) => index);
  const column = region.columns[columnIndexes.indexOf(state.flow.columnIndex)];
  if (!column) throw new Error('Missing active body column');
  const opening = state.pages.at(-1)?.accumulator.sectionRegions[0] ?? region;
  const anchorMargins = opening !== region && placesDrawingsFromOpening(opening, region)
    ? sideMarginsUnlike(opening, region) : undefined;
  return Object.freeze({
    pageIndex: state.flow.pageIndex,
    columnIndex: state.flow.columnIndex,
    flowDomainId: bodyFlowDomainId(state.flow.pageIndex, region.id, state.flow.columnIndex),
    section: region.section,
    cursorPt: Object.freeze({ xPt: column.inlineStartPt, yPt: state.flow.cursorBlockPt }),
    availableBounds: Object.freeze({
      xPt: column.inlineStartPt,
      yPt: state.flow.cursorBlockPt,
      widthPt: column.inlineExtentPt,
      heightPt: Math.max(
        0,
        activeBlockEndPt(state) - state.footnoteReservePt - state.flow.cursorBlockPt,
      ),
    }),
    ...(state.flow.cursorBlockPt === state.flow.pageContentStartBlockPt ? { opensPageColumn: true } : {}),
    pageExtentPt: state.flow.pageContentEndBlockPt - state.flow.pageContentStartBlockPt,
    ...(anchorMargins ? { anchorMargins } : {}),
  });
}

type RegionSection = Readonly<{ section: DeepReadonly<SectionLayoutContext> }>;

/** word-page-anchor-region-registration: whether a drawing anchored in the
 * section region `own` belongs to the page as its first region `opening` states
 * it. Vertical sections and other top or bottom margins are unmeasured. */
function placesDrawingsFromOpening(opening: RegionSection, own: RegionSection): boolean {
  const [from, to] = [opening.section, own.section];
  return sectionWritingMode(from) === 'horizontal-tb' && sectionWritingMode(to) === 'horizontal-tb'
    && from.geometry.marginTop === to.geometry.marginTop && from.geometry.marginBottom === to.geometry.marginBottom;
}

/** The side margins of `region`, where they are not those of `other`. */
function sideMarginsUnlike(region: RegionSection, other: RegionSection) {
  const { marginLeft, marginRight } = region.section.geometry;
  return marginLeft === other.section.geometry.marginLeft && marginRight === other.section.geometry.marginRight
    ? undefined : Object.freeze({ marginLeft, marginRight });
}

function transitionFactory(
  owners: ReadonlyMap<string, BodySectionLayoutInput>,
  reserveForOpening: (owner: BodySectionLayoutInput, pageIndex: number, parityBlank?: boolean, automaticOpening?: boolean) => HeaderFooterReserve,
): BodyPageTransitionFactory {
  const owner = (id: string) => {
    const result = owners.get(id);
    if (!result) throw new Error(`Unknown body section ${id}`);
    return result;
  };
  return {
    openContentPage(event) {
      const nextOwner = owner(event.sectionOccurrenceId);
      const reserve = reserveForOpening(nextOwner, event.pageIndex, false, event.reason === 'overflow');
      const interval = pageBodyInterval(nextOwner, event.pageIndex, reserve);
      const flow = createPageFlowState(flowSection(nextOwner, event.pageIndex), {
        pageIndex: event.pageIndex,
        pageContentStartBlockPt: interval.blockStartPt,
        pageContentEndBlockPt: interval.blockEndPt,
      });
      return { page: openDraft(nextOwner, event.pageIndex, interval, event.reason === 'section-break'), flow };
    },
    openParityBlankPage(event) {
      const blankOwner = owner(event.sectionOccurrenceId);
      const padding = event.reason === 'section-parity';
      const context = sectionContextForPage(blankOwner, event.pageIndex);
      const interval = pageBodyInterval(
        blankOwner,
        event.pageIndex,
        padding ? { top: 0, bottom: 0 } : reserveForOpening(blankOwner, event.pageIndex, true),
      );
      return createCanonicalPageDraft({
        kind: padding ? 'section-blank' : 'parity-blank', pageIndex: event.pageIndex,
        physicalPage: physicalPage(context, interval),
        sectionOccurrenceId: blankOwner.sectionOccurrenceId,
        section: context,
        pageBorders: !padding && blankOwner.pageBordersAuthored ? blankOwner.pageBorders : null,
      });
    },
    openSamePageSectionRegion(page, event, flow) {
      const nextOwner = owner(event.section.sectionOccurrenceId);
      const priorRegions = page.accumulator.sectionRegions;
      const prior = priorRegions.at(-1);
      if (!prior || !('placement' in event)) {
        throw new Error('A same-page section requires explicit retained placement');
      }
      const pageInterval = Object.freeze({
        blockStartPt: page.accumulator.sectionRegions[0]!.blockStartPt,
        blockEndPt: prior.blockEndPt,
      });
      // The section starts below every column of the page (§17.18.77): below
      // the sections before a nextColumn one too, whose columns stand beside it.
      const endAtStart = (region: PageSectionRegionInput): PageSectionRegionInput => (
        region.blockEndPt > flow.regionStartBlockPt
          ? Object.freeze({ ...region, blockEndPt: flow.regionStartBlockPt }) : region
      );
      const startsBelow = event.placement === 'same-page-block';
      const constrainedPrior = startsBelow
        ? endAtStart(prior)
        : (() => {
            const outgoingColumnIndexes = event.outgoingColumnSubset;
            if (!outgoingColumnIndexes || outgoingColumnIndexes.length === 0) {
              throw new Error('A same-page-column transition requires outgoing column ownership');
            }
            return Object.freeze({
              ...prior,
              columnIndexes: Object.freeze([...outgoingColumnIndexes]),
              columns: Object.freeze(outgoingColumnIndexes.map((columnIndex) => {
                const column = prior.section.columns[columnIndex];
                if (!column) throw new Error('Missing outgoing authored column');
                return Object.freeze({
                  inlineStartPt: column.xPt,
                  inlineExtentPt: column.wPt,
                });
              })),
            });
          })();
      const constrainedRegions = Object.freeze([
        ...(startsBelow ? priorRegions.slice(0, -1).map(endAtStart) : priorRegions.slice(0, -1)),
        constrainedPrior,
      ]);
      return Object.freeze({
        ...page,
        accumulator: accumulatePageSectionRegion(
          Object.freeze({ ...page.accumulator, sectionRegions: constrainedRegions }),
          pageRegion(
            nextOwner,
            flow.pageIndex,
            pageInterval,
            flow.regionStartBlockPt,
            event.columnSubset,
            true,
          ),
        ),
      });
    },
  };
}

function acceptNode(
  state: BodyPaginationState,
  retained: ParagraphLayout | TableLayout,
  source: SourceRef,
  blockExtentPt: number,
  fragmentStartKey: string,
  acceptedOccurrenceIds: Set<string>,
  allocations: BodyFlowAllocation[],
  placement?: Readonly<{
    coordinateSpace: 'logical-body' | 'upright-physical';
    xPt: number;
    yPt: number;
    sectionFlowOwnership?: 'host-flow' | 'page';
  }>,
  /** Retained space after still inside `blockExtentPt` (default: all of it). */
  retainedSpaceAfterPt?: number,
): BodyPaginationState {
  const page = state.pages.at(-1);
  if (!page || page.kind !== 'content') throw new Error('Body content requires an active page');
  const region = activeRegion(state);
  const columnIndexes = region.columnIndexes
    ?? region.section.columns.map((_, index) => index);
  const column = region.columns[columnIndexes.indexOf(state.flow.columnIndex)]!;
  const flowDomainId = bodyFlowDomainId(state.flow.pageIndex, region.id, state.flow.columnIndex);
  const occurrenceId = bodyOccurrenceKey(source, flowDomainId, fragmentStartKey);
  if (acceptedOccurrenceIds.has(occurrenceId)) {
    throw new Error(`Duplicate body occurrence acceptance: ${occurrenceId}`);
  }
  acceptedOccurrenceIds.add(occurrenceId);
  const projected = projectBodyOccurrence(retained, {
    occurrenceId,
    destination: {
      coordinateSpace: 'logical-page-points',
      flowDomainId,
      translation: {
        // Ordinary table acquisition owns the complete inline placement:
        // physical jc alignment followed by the acquired leading-axis translation. Move
        // that acquisition-local frame into the page column without
        // normalizing its retained X origin away. Explicit out-of-flow
        // placements and paragraphs continue to own an exact destination.
        xPt: placement
          ? placement.xPt - retained.flowBounds.xPt
          : retained.kind === 'table'
            ? column.inlineStartPt
            : column.inlineStartPt - retained.flowBounds.xPt,
        yPt: (placement?.yPt ?? state.flow.cursorBlockPt) - retained.flowBounds.yPt,
      },
    },
  });
  const ownershipRetained = placement?.sectionFlowOwnership === undefined
    ? projected
    : Object.freeze({ ...projected, sectionFlowOwnership: placement.sectionFlowOwnership });
  const admittedBlockStartPt = placement?.yPt ?? state.flow.cursorBlockPt;
  const contentOwned = ownershipRetained.kind === 'paragraph' && ownershipRetained.ordinaryFlow
    ? (() => {
        // The content lies inside its admitted allocation. An empty mark kept
        // on a full page (wordTrailingEmptyMarkAdmissionAllowancePt) is
        // charged less than its space before, so that space ends with the
        // allocation instead of carrying the mark past the region's end.
        const contentStartPt = admittedBlockStartPt
          + Math.min(ownershipRetained.spacing.beforePt, Math.max(0, blockExtentPt));
        const contentEndPt = admittedBlockStartPt
          + blockExtentPt
          - (retainedSpaceAfterPt ?? ownershipRetained.spacing.afterPt);
        return Object.freeze({
          ...ownershipRetained,
          flowBounds: Object.freeze({
            ...ownershipRetained.flowBounds,
            yPt: contentStartPt,
            // Derive both edges from the admitted allocation before retaining
            // the extent. Spacing collapse reuses the same block-end arithmetic,
            // so adjacent content cannot acquire two floating-point boundaries.
            heightPt: Math.max(0, contentEndPt - contentStartPt),
          }),
        });
      })()
    : ownershipRetained;
  const retainedAtDestination = placement?.coordinateSpace === 'upright-physical'
    ? ({
        ...contentOwned,
        ordinaryFlow: false,
        flowBounds: Object.freeze({
          ...contentOwned.flowBounds,
          heightPt: blockExtentPt,
        }),
      } as typeof contentOwned)
    : contentOwned;
  const transition = placeFlowNode(state.flow, retainedAtDestination, blockExtentPt);
  const place = transition.events[0];
  if (!place || place.type !== 'place') throw new Error('Flow placement did not emit an allocation');
  allocations.push(Object.freeze({
    nodeId: retainedAtDestination.id,
    flowDomainId: retainedAtDestination.flowDomainId,
    blockStartPt: place.blockStartPt,
    blockEndPt: place.blockEndPt,
  }));
  const accumulator = accumulatePagePaintNode(page.accumulator, {
    layer: 'body', node: retainedAtDestination,
    ...(placement?.coordinateSpace === 'upright-physical'
      ? { coordinateSpace: 'upright-physical' as const }
      : {}),
  }, true);
  const pages = [...state.pages];
  pages[pages.length - 1] = Object.freeze({ ...page, accumulator,
    ...(retained.kind === 'table' && placement?.coordinateSpace === 'logical-body' && placement.sectionFlowOwnership === 'host-flow'
      ? { positionedTableEnds: Object.freeze([...page.positionedTableEnds ?? [],
        Object.freeze({ flowDomainId, endPt: placement.yPt + retained.advancePt })]) } : {}),
  });
  return Object.freeze({
    ...state,
    flow: transition.state,
    pages: Object.freeze(pages),
  });
}

/** The wrap geometry the page registry derives from a frame exclusion. */
function frameExclusionFloatRect(carry: FrameCarryObservation): FloatRect {
  const bounds = carry.exclusionBounds;
  return {
    kind: 'frame',
    mode: carry.exclusionMode,
    imageKey: carry.key,
    imageX: carry.bounds.xPt,
    imageY: carry.bounds.yPt,
    imageW: carry.bounds.widthPt,
    imageH: carry.bounds.heightPt,
    xLeft: bounds.xPt,
    xRight: bounds.xPt + bounds.widthPt,
    yTop: bounds.yPt,
    yBottom: bounds.yPt + bounds.heightPt,
    side: 'bothSides',
    distLeft: 0, distRight: 0, distTop: 0, distBottom: 0,
    paraId: 0,
  };
}

/**
 * WORD_TEXT_FRAME_PRECEDING_TEXT_PUSH: whether a frame's exclusion meets the
 * line bands of ordinary content (paragraph lines, tables) accepted earlier in
 * its flow domain on the active page. Frames themselves never push frames.
 */
function frameMeetsEarlierFlowContent(
  state: BodyPaginationState,
  flowDomainId: string,
  carry: FrameCarryObservation,
): boolean {
  const page = state.pages.at(-1);
  if (!page || page.kind !== 'content') return false;
  // A line occupies its whole column band (its ink extent is not what wraps).
  const column = acquisitionLocation(state).availableBounds;
  const left = carry.exclusionBounds.xPt;
  const right = left + carry.exclusionBounds.widthPt;
  if (column.xPt >= right || column.xPt + column.widthPt <= left) return false;
  const meets = createFloatLineBandPredicate(frameExclusionFloatRect(carry));
  const crosses = (bounds: LayoutRect) => meets(bounds.yPt, bounds.heightPt);
  for (const entry of page.accumulator.paint) {
    if (entry.layer !== 'body') continue;
    const node = entry.node;
    if (node.kind !== 'paragraph' && node.kind !== 'table') continue;
    if (node.flowDomainId !== flowDomainId) continue;
    if (node.kind === 'paragraph') {
      if (!node.ordinaryFlow) continue;
      const bands = node.lines.length > 0 ? node.lines.map((line) => line.bounds) : [node.flowBounds];
      if (bands.some(crosses)) return true;
      continue;
    }
    if (node.ordinaryFlow === false) continue;
    if (crosses(node.flowBounds)) return true;
  }
  return false;
}

function paragraphFragmentStartKey(cursor: ParagraphFragmentCursor): string {
  return cursor.boundary === null
    ? 'root'
    : cursor.boundary.sourceTextStart !== undefined
      ? `source:${cursor.boundary.sourceTextStart + cursor.boundary.charOffset}${cursor.boundary.trailingEmptyLine ? ':empty-line' : ''}`
    : `paragraph:${cursor.boundary.segIndex}:${cursor.boundary.charOffset}${cursor.boundary.trailingEmptyLine ? ':empty-line' : ''}`;
}

const documentColumns = new WeakMap<BodyLayoutInput, boolean>();
/** WORD_PAGE_BREAK_LINE_OCCUPANCY: whether the document has a multi-column
 * section or a body column break; computed once per layout input. */
function documentHasColumns(input: BodyLayoutInput): boolean {
  let known = documentColumns.get(input);
  if (known === undefined) {
    known = input.initialSection.context.columns.length > 1
      || input.sequence.some((entry) => (entry.kind === 'authored-break' && entry.break === 'column')
        || (entry.kind === 'begin-section' && entry.section.context.columns.length > 1));
    documentColumns.set(input, known);
  }
  return known;
}

/** WORD_PAGE_BREAK_LINE_OCCUPANCY: the entry the paginator lays out next
 * after a page break (past its retained split mark), when it is the one
 * successor #2505 r10/r12 measured with more than one control; otherwise
 * 'decline', which keeps the earlier path. Admitted, and nothing else, by the
 * parser's raw source scan (parser break_line_source: WordprocessingML
 * elements only, read before any Markup Compatibility processing, for a
 * direct child of w:body): the body paragraph right after
 * the break paragraph, of text only (an empty paragraph included, no break of
 * any kind, no section properties, no field open around it, a shown mark),
 * carrying no note shapes, without a frame, pageBreakBefore or a
 * section-mark collapse. A
 * table, a hidden paragraph the body loop consumes, and anything else keep
 * the earlier path (each was measured by one control or none). A retained
 * split mark is passed over only when it is nothing but its mark (#2505 r9):
 * one that carries an anchor (a bookmark or comment range, which resolve
 * where the mark is laid out) or paints by itself keeps the earlier path,
 * where it is laid out. */
function effectiveBreakLineSuccessor(
  sequence: BodyLayoutInput['sequence'],
  breakIndex: number,
  splitMark: boolean,
  sectionPageIndex?: number,
): number | 'decline' {
  if (splitMark) {
    const mark = sequence[breakIndex + 1];
    if (mark?.kind !== 'body-block' || mark.block.kind !== 'paragraph' || mark.block.markOnly !== true) {
      return 'decline';
    }
  }
  let index = breakIndex + (splitMark ? 2 : 1);
  // WORD_SECTION_MARK_PAGE_BREAK: the lone mark before a section start that
  // stands for the break.
  const breakEntry = sequence[breakIndex];
  const loneMark = breakEntry?.kind === 'authored-break' && breakEntry.sectionStartReplacesBreak === true
    && sequence[index]?.kind === 'body-block';
  if (loneMark) index++;
  // The splitter emits both the page break and its section boundary.
  // Only pass over a boundary that can stand for the break.
  const boundary = sequence[index];
  if (sectionPageIndex !== undefined && boundary?.kind === 'begin-section'
    && boundary.section.startType === 'nextPage') {
    const incoming = sectionContextForPage(boundary.section, sectionPageIndex);
    if (incoming.columns.length > 1 || sectionWritingMode(incoming) !== 'horizontal-tb') return 'decline';
    // The mark is what follows the break; nothing of the next section does.
    if (loneMark) return index;
    index++;
  }
  const entry = sequence[index];
  if (entry?.kind !== 'body-block') return 'decline';
  const block = entry.block;
  return block.kind === 'paragraph'
    && block.onlyTextualContent === true
    && block.measuredText === true
    && block.carriedAnchorRuns !== true
    && block.framed === undefined
    && block.textFrameMember !== true
    && !block.pageBreakBefore
    && block.sectionMarkRole === undefined
    && (block.pageOwnedAnchorOccurrenceIds?.length ?? 0) === 0
    ? index
    : 'decline';
}

function isUndecoratedInklessMark(layout: ParagraphLayout): boolean {
  return layout.paragraphMark !== undefined
    && layout.lines.length === 0
    && layout.shading === undefined
    && layout.borders.length === 0
    && layout.resources.length === 0
    && layout.drawings.length === 0
    && layout.textBoxes.length === 0;
}

function locationAfter(
  location: BodyAcquisitionLocation,
  blockExtentPt: number,
): BodyAcquisitionLocation {
  const yPt = location.cursorPt.yPt + blockExtentPt;
  const blockEndPt = location.availableBounds.yPt + location.availableBounds.heightPt;
  return Object.freeze({
    ...location,
    cursorPt: Object.freeze({ ...location.cursorPt, yPt }),
    availableBounds: Object.freeze({
      ...location.availableBounds,
      yPt,
      heightPt: Math.max(0, blockEndPt - yPt),
    }),
  });
}

function sectionContentPage(draft: CanonicalPageDraft) {
  return {
    pageIndex: draft.accumulator.pageIndex,
    sectionRegions: draft.accumulator.sectionRegions.map((region) => ({
      sectionOccurrenceId: region.sectionOccurrenceId,
      flowDomainIds: (region.columnIndexes ?? region.section.columns.map((_, index) => index))
        .map((columnIndex) => bodyFlowDomainId(draft.accumulator.pageIndex, region.id, columnIndex)),
    })),
    contentFlowDomainIds: [
      ...draft.accumulator.readingOrder.map((node) => node.flowDomainId),
      ...draft.breakFlowDomainIds ?? [],
    ],
  };
}

/** WORD_SECTION_START_DISPLAYED_PARITY: the first displayed number of a
 * section and whether an empty page precedes it, both from displayed numbers.
 * The empty page has no stories; NUMPAGES keeps the physical count. */
function sectionStartNumber(owner: BodySectionLayoutInput, previous: number): number {
  const number = owner.pageNumbering.start ?? previous + 1;
  const odd = number % 2 !== 0;
  return (owner.startType === 'oddPage' && !odd) || (owner.startType === 'evenPage' && odd)
    ? number + 1 : number;
}

function sectionBlankKind(owner: BodySectionLayoutInput, outgoingNumber: () => number) {
  if (owner.pageLayout.physicalSectionParity) {
    // ODF §19.493 right/left page styles keep physical padding and its page objects.
    return owner.startType === 'oddPage' ? 'odd' : owner.startType === 'evenPage' ? 'even' : undefined;
  }
  if (owner.startType === 'continuous' || owner.startType === 'nextColumn') return undefined;
  if (owner.pageNumbering.start === null
    ? owner.startType === 'nextPage'
    : !owner.evenAndOddHeaders && !owner.pageLayout.mirrorMargins) return undefined;
  const previous = outgoingNumber();
  return (sectionStartNumber(owner, previous) - previous) % 2 === 0 ? 'section' : undefined;
}

function firstOwnedDisplayNumber(
  owner: BodySectionLayoutInput,
  pageIndex: number,
  previous: number | undefined,
  firstContentPageIndex: number | undefined,
): number {
  if (previous !== undefined && !owner.pageLayout.physicalSectionParity
    && owner.startType !== 'continuous' && owner.startType !== 'nextColumn') {
    return sectionStartNumber(owner, previous);
  }
  return owner.pageNumbering.start === null ? (previous ?? 0) + 1
    : wordContinuousSectionRestartDisplayNumber(
      owner.pageNumbering.start, pageIndex, firstContentPageIndex ?? pageIndex);
}

/** Single authority for page numbering, ownership and story-slot context at
 * opening and final observation/composition. §17.6.12, §17.10.1/.6.
 * Compatibility rule: word-continuous-section-page-number-restart anchors
 * a restart to retained section content,
 * including shared pages and an authored page break, but excludes
 * transition-only empty regions. */
function resolvePageStoryContext(
  owner: BodySectionLayoutInput,
  pageIndex: number,
  previousNumber: LayoutPage['pageNumber'] | undefined,
  firstContentPageIndex: number | undefined,
  kind: CanonicalPageDraft['kind'],
  continuesNumbering = false,
) {
  const firstPageOfSection = previousNumber?.sectionOccurrenceId !== owner.sectionOccurrenceId;
  let displayNumber = (previousNumber?.displayNumber ?? 0) + 1;
  if (kind === 'section-blank') {
    // The rounded section start already accounts for the skipped number.
    // Restart padding has no number of its own and retains the prior value.
    if (!continuesNumbering) displayNumber = previousNumber!.displayNumber;
  } else if (firstPageOfSection) {
    displayNumber = firstOwnedDisplayNumber(owner, pageIndex, previousNumber?.displayNumber, firstContentPageIndex);
  }
  return {
    owner,
    pageIndex,
    section: sectionContextForPage(owner, pageIndex),
    firstPageOfSection,
    parityBlank: kind !== 'content',
    sectionBlank: kind === 'section-blank',
    firstContentPageIndex,
    pageNumber: { displayNumber, format: owner.pageNumbering.format ?? 'decimal',
      sectionOccurrenceId: owner.sectionOccurrenceId },
  };
}

type PageStoryContext = ReturnType<typeof resolvePageStoryContext>;

function finalize(state: BodyPaginationState, owners: ReadonlyMap<string, BodySectionLayoutInput>) {
  const contentFirstAppearance = sectionContentFirstAppearancePageIndices(state.pages.map(sectionContentPage));
  let previousNumber: LayoutPage['pageNumber'] | undefined;
  const pageStoryContexts: PageStoryContext[] = [];
  const pages = state.pages.map((draft, index) => {
    const owner = owners.get(draft.accumulator.sectionOccurrenceId)!;
    // Padding belongs to the outgoing section but always precedes the incoming page.
    const continuesNumbering = draft.kind === 'section-blank'
      && owners.get(state.pages[index + 1]!.accumulator.sectionOccurrenceId)!.pageNumbering.start === null;
    const context = resolvePageStoryContext(owner, draft.accumulator.pageIndex,
      previousNumber, contentFirstAppearance.get(owner.sectionOccurrenceId), draft.kind, continuesNumbering);
    const { pageNumber, firstPageOfSection: firstSectionOwnedPage } = context;
    if (draft.kind !== 'section-blank') previousNumber = pageNumber;
    pageStoryContexts.push(context);
    if (draft.kind !== 'content') {
      return createParityBlankLayoutPage({
        pageIndex: draft.accumulator.pageIndex,
        physicalPage: draft.accumulator.physicalPage,
        sectionOccurrenceId: draft.accumulator.sectionOccurrenceId,
        section: draft.accumulator.section,
        pageBorders: draft.accumulator.pageBorders,
        firstSectionOwnedPage,
        pageNumber,
      });
    }
    return finalizeLayoutPage(draft.accumulator, pageNumber, firstSectionOwnedPage);
  });
  const visited = new WeakSet<object>();
  const diagnostics = pages.flatMap((page) =>
    pageLayerNodes(page).flatMap(({ node }) => nestedStoryDiagnostics(node, visited)));
  const layout: DocumentLayout = { pages, diagnostics };
  // Convergence candidates are private to this synchronous pagination call.
  // Validating and deep-freezing the full document graph here repeated that
  // O(document) boundary for every anchor/header/footer pass. The accepted
  // composed layout crosses the invariant/freeze boundary exactly once below.
  return { layout, pageStoryContexts: Object.freeze(pageStoryContexts) };
}

/** One completed body-pagination pass. */
export type BodyPaginationPassResult = Readonly<{
  /** The balances the pass settled itself, with those it was given. */
  balances?: BodyBalancePlan;
  layout: DocumentLayout;
  session: BodyLayoutSession;
  /** Finalization resolves these with the same authority used at page opening. */
  pageStoryContexts: readonly PageStoryContext[];
  allocations: readonly BodyFlowAllocation[];
  endnoteLayoutsByPage: ReadonlyMap<number, readonly NoteLayout[]>;
  footnoteReserveByPage: ReadonlyMap<number, number>;
  footnoteLayoutsByPage: ReadonlyMap<number, readonly NoteLayout[]>;
  /** Non-zero source-cut shifts of continued tails (FootnotePartition.hostShiftPt). */
  footnoteHostShiftsByPage: ReadonlyMap<number, ReadonlyMap<string, number>>;
  /** Every read of the anchor-convergence carry, in pass order. */
  anchorInputs: readonly PageAnchorInputEvent[];
  /** `anchorInputs` serialized for exact comparison between passes. */
  serializedAnchorInputs: readonly string[];
  /** Text-anchored frame groups accepted in this pass, in acceptance order
   * (WORD_TEXT_FRAME_PRECEDING_TEXT_PUSH). */
  frameObservations: readonly PlacedFrameObservation[];
  frameAnchorObservations: readonly FrameAnchorObservation[];
  /** The header drawings each page was laid out around. */
  headerDrawingsByPage: ReadonlyMap<number, readonly PageStoryDrawingExclusion[]>;
}>;

interface BodyPaginationPassObserver {
  shouldPublish(committedPages: number): boolean;
  /** `noteLimit` lowers a candidate published page limit for note recovery
   * (`notePublicationPageLimit`); absent, notes impose no bound. */
  publish(pass: BodyPaginationPassResult, processedEntries: number, noteLimit?: NotePublicationLimit): void;
  /** Receives, in pass order, every value the pass reads from the page-anchor
   * convergence carry (see `anchorStablePageLimit`). */
  onPageAnchorInput?(event: PageAnchorInputEvent): void;
  /** Retract only the live page's speculative reads after rejected capacity.
   * Closed pages and their discovery plan are never rolled back. */
  onPageAnchorRollback?(pageIndex: number): void;
  /** Whether the applied anchor plan is still being discovered through this
   * page. The pass suspends (yields) before reading the plan there until it
   * is not, so whoever drives it can make progress elsewhere meanwhile. */
  pageAnchorPlanPending?(pageIndex: number): boolean;
  /** Receives the committed page drafts at each suspension point; all but
   * the last (live) one are closed. */
  onPageDrafts?(pages: readonly CanonicalPageDraft[]): void;
}

type PageStartAnchors = PageAnchorPrescanInput['anchors'];

/** Lowers a candidate first-unpublished page index (#2113). */
type NotePublicationLimit = (pageIndexLimit: number) => number;

/** Receives provisional snapshots of one or more passes of the canonical
 * session; `pageIndexLimit` bounds the leading pages the caller may show. */
interface BodyPagePublisher {
  /** Pages already delivered; a publication must extend this prefix. */
  readonly publishedPages: number;
  readonly failed: boolean;
  publish(
    pass: BodyPaginationPassResult,
    processedEntries: number,
    pageIndexLimit: number,
    noteLimit?: NotePublicationLimit,
  ): void;
}

/** Checkpoint schedule for one pass: publish when the committed page count
 * doubles, and only while the pass can still extend the published prefix. */
function passPublicationObserver(
  publisher: BodyPagePublisher,
  pageIndexLimit: (pass: BodyPaginationPassResult) => number,
  extra: Readonly<{
    onPageAnchorInput?: (event: PageAnchorInputEvent) => void;
    onPageAnchorRollback?: (pageIndex: number) => void;
    canExtend?: () => boolean;
  }> = {},
): BodyPaginationPassObserver {
  let nextCheckpoint = 1;
  return {
    // One committed page beyond the published prefix is the live page, which
    // is never published; a checkpoint needs at least one more.
    shouldPublish: (committedPages) => (
      !publisher.failed
      && committedPages >= Math.max(nextCheckpoint, publisher.publishedPages + 2)
      && (extra.canExtend?.() ?? true)
    ),
    publish: (pass, processedEntries, noteLimit) => {
      const pages = pass.layout.pages.length;
      nextCheckpoint = Math.max(pages + 1, pages * 2);
      publisher.publish(pass, processedEntries, pageIndexLimit(pass), noteLimit);
    },
    ...(extra.onPageAnchorInput ? { onPageAnchorInput: extra.onPageAnchorInput } : {}),
    ...(extra.onPageAnchorRollback ? { onPageAnchorRollback: extra.onPageAnchorRollback } : {}),
  };
}

/** The page index of a pass snapshot's live (last, still open) page. */
function livePageIndex(pass: BodyPaginationPassResult): number {
  return pass.layout.pages.at(-1)?.pageIndex ?? 0;
}

/** Optional observer for paintable snapshots of the canonical pagination
 * session: the seed pass, or for a document with page-owned anchors each pass
 * of the unseeded anchor convergence, limited to pages that convergence can no
 * longer change. The generator continues from the same suspended state after
 * every publication; no source prefix is replayed. */
export interface BodyPaginationObserver {
  onPages(layout: DocumentLayout, processedEntries: number): void;
}

function paginationPassResult(
  state: BodyPaginationState,
  owners: ReadonlyMap<string, BodySectionLayoutInput>,
  session: BodyLayoutSession,
  allocations: readonly BodyFlowAllocation[],
  footnoteReserveByPage: ReadonlyMap<number, number>,
  footnoteLayoutsByPage: ReadonlyMap<number, readonly NoteLayout[]>,
  footnoteHostShiftsByPage: ReadonlyMap<number, ReadonlyMap<string, number>>,
  anchorInputs: readonly PageAnchorInputEvent[] = [],
  serializedAnchorInputs: readonly string[] = [],
  frameObservations: readonly PlacedFrameObservation[] = [],
  frameAnchorObservations: readonly FrameAnchorObservation[] = [],
  endnoteLayoutsByPage: ReadonlyMap<number, readonly NoteLayout[]> = new Map(),
  headerDrawingsByPage: BodyPaginationPassResult['headerDrawingsByPage'] = new Map(),
): BodyPaginationPassResult {
  const { layout, pageStoryContexts } = finalize(state, owners);
  const retainedPageIndexes = new Set(layout.pages.map((page) => page.pageIndex));
  const retainedNodeIds = new Set(layout.pages.flatMap((page) => (
    pageLayerNodes(page).map(({ node }) => node.id)
  )));
  // Retained node ids extend their body occurrence key (projectBodyOccurrence).
  const retainedOccurrenceIds = new Set([...retainedNodeIds].map((id) => id.split('/node/')[0]!));
  return Object.freeze({
    layout,
    session,
    pageStoryContexts,
    allocations: Object.freeze(allocations.filter((allocation) => (
      retainedNodeIds.has(allocation.nodeId)
    ))),
    endnoteLayoutsByPage: new Map([...endnoteLayoutsByPage]
      .filter(([pageIndex]) => retainedPageIndexes.has(pageIndex))),
    footnoteReserveByPage: new Map([...footnoteReserveByPage]
      .filter(([pageIndex]) => retainedPageIndexes.has(pageIndex))),
    footnoteLayoutsByPage: new Map([...footnoteLayoutsByPage]
      .filter(([pageIndex]) => retainedPageIndexes.has(pageIndex))),
    footnoteHostShiftsByPage: new Map([...footnoteHostShiftsByPage]
      .filter(([pageIndex]) => retainedPageIndexes.has(pageIndex))
      .map(([pageIndex, shifts]) => [pageIndex, new Map(shifts)])),
    anchorInputs: Object.freeze([...anchorInputs]),
    serializedAnchorInputs: Object.freeze([...serializedAnchorInputs]),
    // An acceptance a later transaction replaced leaves no retained node.
    frameObservations: Object.freeze(frameObservations.filter((observation) => (
      retainedOccurrenceIds.has(observation.nodeId)
    ))),
    frameAnchorObservations: Object.freeze([...frameAnchorObservations]),
    headerDrawingsByPage,
  });
}

/**
 * A pagination computation that can be driven one body entry at a time.
 *
 * Every pass in this module is written as a generator so that the SAME code can
 * run to completion synchronously (`drainPagination`) or be spread across event-
 * loop turns (`drainPaginationAsync` in `body-paginator-async.ts`). Suspending
 * between body entries is safe because an entry boundary is the one point where
 * the pass holds no half-applied state: the immutable `BodyPaginationState` has
 * just been committed, and the kernel session's acquisition cursor sits between
 * blocks. A generator — rather than hoisting the pass's locals into an explicit
 * context object — keeps that state exactly where it already lives, so the
 * resumable and non-resumable paths cannot drift apart.
 *
 * The yielded value is the number of pages committed so far, which is what
 * progressive consumers watch.
 */
export type PaginationSteps<T> = Generator<number, T, void>;

/** Run a pagination generator straight through, ignoring the step boundaries. */
export function drainPagination<T>(steps: PaginationSteps<T>): T {
  let step = steps.next();
  while (!step.done) step = steps.next();
  return step.value;
}

type PageWrapDestination = Readonly<{
  kind: 'drawing';
  occurrenceId: string;
  paragraphSource: SourceRef;
  sectionMargins?: BodyAcquisitionLocation['anchorMargins'];
  pageIndex: number;
  flowDomainId: string;
}> | Readonly<{
  kind: 'floating-table';
  occurrenceId: string;
  tableSource: SourceRef;
  bounds: Readonly<{ xPt: number; yPt: number; widthPt: number; heightPt: number }>;
  pageIndex: number;
  flowDomainId: string;
}> | Readonly<{
  kind: 'frame';
  occurrenceId: string;
  paragraphSource: SourceRef;
  pageIndex: number;
  flowDomainId: string;
  carry: FrameCarryObservation;
}> | Readonly<{
  /** WORD_TEXT_FRAME_PRECEDING_TEXT_PUSH: the frames of `runKey` may not be
   * placed in this flow domain, because their anchor paragraph started in a
   * later one. Never prescanned. */
  kind: 'frame-deferral';
  occurrenceId: string;
  runKey: string;
  pageIndex: number;
  flowDomainId: string;
}>;

/** A paragraph-relative drawing that wraps earlier lines of its page
 * (WORD_LATER_ANCHOR_EARLIER_LINE_WRAP), with its first placement there. */
type PlacedHostDrawing = Readonly<{
  occurrenceId: string;
  paragraphSource: SourceRef;
  flowDomainId: string;
  /** The flow domain that its exclusion is registered in: its own, or the
   * first one of the page where it stands over the text of another. */
  registeredIn: string;
  carry: CarriedHostAnchor;
}>;

/** Where the anchor paragraph of a frame run started, against its frames. */
type FrameAnchorObservation = Readonly<{
  runKey: string;
  framesPageIndex: number;
  framesFlowDomainId: string;
  /** The frames' flow domain held earlier content, so moving them can help. */
  framesAfterContent: boolean;
  anchorPageIndex: number;
  anchorFlowDomainId: string;
}>;

/** A text-anchored frame group as accepted in one pass, with whether its
 * exclusion meets text laid out before it in its flow domain on that page. */
type PlacedFrameObservation = Readonly<{
  nodeId: string;
  pageIndex: number;
  flowDomainId: string;
  meetsEarlierContent: boolean;
  carry: FrameCarryObservation;
}>;

/** Whether the passes of a run settle drawings over earlier lines
 * (settleHostDrawingsBeforePageClose), and whether one found any. */
type HostDrawingRun = { readonly settles: boolean; found: boolean };

function* paginateBodyPassSteps(
  hostDrawingRun: HostDrawingRun,
  input: BodyLayoutInput,
  services: LayoutServices,
  options: LayoutOptions,
  reserves: readonly HeaderFooterReserve[],
  anchorDestinations: ReadonlyMap<string, PageWrapDestination> | null,
  minimumTablePageBySource: ReadonlyMap<string, number> | null,
  balancePlan: BodyBalancePlan,
  observer?: BodyPaginationPassObserver,
  anchorLineDeferrals: AnchorLineDeferrals | null = null,
): PaginationSteps<BodyPaginationPassResult> {
  const maxPages = bodyLayoutPageLimit(layoutLimitScaleOf(services));
  const kernel = bodyLayoutKernelOf(services);
  if (!kernel) throw new Error('Body layout kernel is not attached to the supplied services');
  const owners = ownerMap(input);
  const compat = input.compat ?? DEFAULT_DOCX_COMPAT_PROFILE;
  // WORD_PAGE_WIDE_FOOTNOTE_AREA: only the live page replays when its common area changes.
  const pageLocalNotes = compat.pageWideFootnoteArea
    && (input.initialSection.context.columns.length > 1 || input.sequence.some(entry =>
      entry.kind === 'begin-section' && entry.section.context.columns.length > 1));
  // A failed note guard replays only the live physical page. Anchor observers
  // journal those reads too, so recovery can retract that page without
  // changing ordinary observation timing or restarting a closed prefix.
  const canRecoverOnPage = pageLocalNotes || observer?.onPageAnchorInput === undefined
    || observer.onPageAnchorRollback !== undefined;
  const acceptedOccurrenceIds = new Set<string>();
  const allocations: BodyFlowAllocation[] = [];
  let reserveSession: BodyLayoutSession | undefined;
  let previousPageContext: PageStoryContext | undefined;
  const contentFirstAppearance = new Map<string, number>();
  let nextContentPageIndex = 0;
  // Track the run of pages with the same page-level owner. Its first
  // number can move until retained content appears, but the preceding
  // run is complete. Section padding is counted by sectionStartNumber.
  let firstOwnedPageIndex = 0;
  let precedingDisplayNumber: number | undefined;
  const outgoingNumber = () => {
    const { owner, pageIndex, parityBlank } = previousPageContext!;
    const { sectionOccurrenceId } = owner;
    // At a section boundary the live page hasn't joined the closed-page
    // index yet. Read it without caching it in case note recovery replays it.
    let firstContent = contentFirstAppearance.get(sectionOccurrenceId);
    if (firstContent === undefined && pageIndex > firstOwnedPageIndex
      && !parityBlank && pageIndex >= nextContentPageIndex) {
      firstContent = sectionContentFirstAppearancePageIndices([sectionContentPage(state.pages[pageIndex]!)])
        .get(sectionOccurrenceId);
    }
    return firstOwnedDisplayNumber(owner, firstOwnedPageIndex, precedingDisplayNumber, firstContent)
      + (pageIndex - firstOwnedPageIndex);
  };
  const storyReferences = fieldAcquisitionContextOf(services).pageStoryReferences;
  const measuredOpeningReserves = new Map<number, HeaderFooterReserve>();
  // ECMA-376 §17.6.11: when a repeat pass opens an unseen physical page,
  // measure its selected story with that page's owner/slot/number. Discovery
  // stays observation-free; no other page's reserve or note plan is borrowed.
  // Ordinary preflight/admission keeps the previous pass's observations
  // (zero for unseen pages), preserving its fit decisions. After rejection,
  // freshPageExtent measures unseen recovery destinations separately;
  // exact final reserve convergence still validates the resulting pages.
  const measureReserveForOpening = (owner: BodySectionLayoutInput, pageIndex: number, parityBlank = false, automaticOpening = false): HeaderFooterReserve => {
    // A newly measured page may be smaller than the last complete pass's
    // unseen-page fit input. If overflow leaves that physical page empty,
    // observe the geometry already opened before trying another opening.
    // Retry the reserve pass; keep every fit/admission consumer on
    // the previous-observation contract. Authored blanks and pages that advanced
    // body or incoming notes are not failed openings. No footnote plan is minted.
    // Exact numbering does not remove this case: an indivisible row with a note
    // can fit the unseen-page preflight but not its actual first/default band.
    // Without refinement the cantSplit production regressions exhaust 10,000
    // empty pages. Replay shares the hard ledger; it cannot mint work credits.
    if (automaticOpening && !state.flow.pageHasContent && state.footnoteReservePt === 0
      && measuredOpeningReserves.has(state.flow.pageIndex)) {
      throw new OpenedPageReserveObservation(Object.freeze(Array.from(
        { length: Math.max(reserves.length, state.flow.pageIndex + 1) },
        (_, index) => measuredOpeningReserves.get(index) ?? reserves[index] ?? Object.freeze({ top: 0, bottom: 0 }),
      )));
    }
    // Every closed content page is scanned once. Reuse finalization's exact
    // content-domain projection; a continuous empty region earns no restart.
    if (pageIndex > 0) {
      while (nextContentPageIndex < state.pages.length) {
        const draft = state.pages[nextContentPageIndex++]!;
        for (const [id, first] of sectionContentFirstAppearancePageIndices([sectionContentPage(draft)])) {
          if (!contentFirstAppearance.has(id)) contentFirstAppearance.set(id, first);
        }
      }
    }
    if (previousPageContext && previousPageContext.owner.sectionOccurrenceId !== owner.sectionOccurrenceId) {
      precedingDisplayNumber = outgoingNumber();
      firstOwnedPageIndex = pageIndex;
    }
    const observed = reserves[pageIndex];
    // Finalization may discover the content anchor after an authored empty page.
    // Keep that exact observation when the owner matches; current retained
    // content takes precedence when this pass has already established it.
    const firstContent = contentFirstAppearance.get(owner.sectionOccurrenceId)
      ?? (observed?.observedPage?.owner === owner.sectionOccurrenceId
        ? observed.observedPage.firstContentPageIndex : undefined);
    const context = resolvePageStoryContext(owner, pageIndex,
      previousPageContext?.pageNumber, firstContent, parityBlank ? 'parity-blank' : 'content');
    const { firstPageOfSection, pageNumber } = context;
    previousPageContext = context;
    const matching = observed?.observedPage?.owner === owner.sectionOccurrenceId
      && observed.observedPage.firstPageOfSection === firstPageOfSection
      && observed.observedPage.parityBlank === parityBlank
      && observed.observedPage.pageNumber.displayNumber === pageNumber.displayNumber
      && observed.observedPage.pageNumber.format === pageNumber.format;
    if (parityBlank || reserves.length === 0) return { top: 0, bottom: 0 };
    if (matching) return observed!;
    if (!reserveSession) throw new Error('Unobserved page reserve requires an open story session');
    const reserve = Object.freeze({
      ...measurePageHeaderFooterReserve(reserveSession, context, compat.headerFooterDisplayedExtent, liftsFootnotes(input) ? 'measure' : undefined,
        storyReferencesOf(storyReferences, pageIndex)),
      observedPage: { owner: owner.sectionOccurrenceId, firstPageOfSection, parityBlank, pageNumber,
        ...(context.firstContentPageIndex === undefined ? {}
          : { firstContentPageIndex: context.firstContentPageIndex }) },
    });
    measuredOpeningReserves.set(pageIndex, reserve);
    return reserve;
  };
  const openedReserves = new Map<number, HeaderFooterReserve>();
  // The positioned header and footer tables of each opened page.
  const openedStoryTables = new Map<number, readonly PageStoryTableExclusion[]>();
  // The wrapped drawings of its header, in the first pass once its story is laid out.
  const openedStoryDrawings = new Map<number, readonly PageStoryDrawingExclusion[]>();
  const reserveForOpening: typeof measureReserveForOpening = (owner, pageIndex, ...rest) => {
    const reserve = measureReserveForOpening(owner, pageIndex, ...rest);
    const attempt = bodiesAtStoryTables.get(input);
    openedReserves.set(pageIndex, reserve);
    if (reserve.tableExclusions && attempt !== 'ignored') {
      openedStoryTables.set(pageIndex, reserve.tableExclusions);
      if (!attempt) bodiesAtStoryTables.set(input, 'met');
    } else openedStoryTables.delete(pageIndex);
    if (reserve.drawingExclusions && attempt !== 'ignored') {
      openedStoryDrawings.set(pageIndex, reserve.drawingExclusions);
      if (!attempt) bodiesAtStoryTables.set(input, 'met');
    } else openedStoryDrawings.delete(pageIndex);
    return reserve;
  };
  const initialReserve = reserveForOpening(input.initialSection, 0);
  const initialInterval = pageBodyInterval(input.initialSection, 0, initialReserve);
  const initialFlow = createPageFlowState(flowSection(input.initialSection, 0), {
    pageContentStartBlockPt: initialInterval.blockStartPt,
    pageContentEndBlockPt: initialInterval.blockEndPt,
  });
  let state = createBodyPaginationState(
    initialFlow,
    openDraft(input.initialSection, 0, initialInterval),
  );
  const balances = new Map(balancePlan);
  const betweenPasses = sectionsBalancedBetweenPasses(input);
  const balanceTargetFor = (target: BodyPaginationState): number | null => {
    const planned = balances.get(target.flow.section.sectionOccurrenceId);
    return planned?.pageIndex === target.flow.pageIndex ? planned.targetPt : null;
  };
  /** Whether the page settles the balance of `region`, which `incoming` follows. */
  const settlesBalanceOf = (region: PageSectionRegionInput, incoming: PageSectionRegionInput | undefined): boolean => (
    canRecoverOnPage && !betweenPasses.has(region.sectionOccurrenceId)
      && owners.get(incoming?.sectionOccurrenceId ?? '')?.startType === 'continuous');
  const balancedOnce = new Set<string>();
  /** The balanced sections that the next layout of the page shows beside other
   * tables or drawings. They keep their target until those of the page are
   * settled; it is then taken again from that layout, whose lines are as wide
   * as the tables and drawings leave them in each column. */
  const staleBalances = new Set<string>();
  /** The sections of the live page whose columns are still to be balanced. */
  const unbalancedRegions = (): readonly PageSectionRegionInput[] => {
    const regions = state.pages.at(-1)?.accumulator.sectionRegions ?? [];
    return regions.filter((region, index) => (
      region.section.columns.length > 1
      && (region.columnIndexes?.length ?? region.section.columns.length) === region.section.columns.length
      && !balances.has(region.sectionOccurrenceId) && settlesBalanceOf(region, regions[index + 1])));
  };
  state = setBodyBalanceTarget(state, balanceTargetFor(state));
  const factory = transitionFactory(owners, reserveForOpening);
  // Source entry whose paragraph or keep-with-next set was relocated to a new
  // physical page by automatic overflow. Compatibility rules:
  // word-automatic-paragraph-top-spacing and word-automatic-keep-next-start-spacing.
  let automaticPageStartEntryIndex: number | null = null;
  // The same relocation into the next column of the current page, with the
  // flow state that opened that column: the column is still empty while
  // `state.flow` is that object. Only an overflow at the region end opens
  // one, not a continuous section's balance cut, and only in a region that
  // starts at the page's body top. Compatibility rule:
  // word-automatic-column-top-spacing.
  let automaticColumnStart: Readonly<{ entryIndex: number; flow: PageFlowState; atBodyTop: boolean }> | null = null;
  // Compatibility rule: word-standalone-hard-page-break-top-spacing.
  let standaloneHardPageStartEntryIndex: number | null = null;
  const session = kernel.openBodyLayoutSession({
    source: input.source,
    section: input.initialSection.context,
    initialLocation: acquisitionLocation(state),
    ...(bodiesWithoutFloatMoves.has(input) ? { withoutFloatMoves: true } : {}),
  }, services, options);
  const notePolicy = noteOverflowPolicyOf(services);
  notePolicy?.openBodyPass();
  // WORD_STORY_NARROWED_BAND_ROW_FIRST_UNIT in the reserve-free first pass:
  // whether the stories of the page the flow is on (the last one opened,
  // previousPageContext) narrow its body interval, measured as an opening
  // of a later pass measures them. Asked only for a fragment that pass
  // could not place (the table loop), once per page.
  const measuredStoryNarrowing = new Map<number, boolean>();
  const storyNarrowedWhenMeasured = (): boolean => {
    const pageIndex = state.flow.pageIndex;
    const known = measuredStoryNarrowing.get(pageIndex);
    if (known !== undefined) return known;
    const page = state.pages.at(-1);
    const owner = page?.kind === 'content' ? owners.get(page.accumulator.sectionOccurrenceId) : undefined;
    let narrowed = false;
    if (owner && previousPageContext && !previousPageContext.parityBlank) {
      const interval = pageBodyInterval(owner, pageIndex, measurePageHeaderFooterReserve(
        session, previousPageContext, compat.headerFooterDisplayedExtent, undefined, storyReferencesOf(storyReferences, pageIndex),
      ));
      narrowed = storyNarrowsBodyInterval(sectionContextForPage(owner, pageIndex), interval.blockStartPt, interval.blockEndPt);
    }
    measuredStoryNarrowing.set(pageIndex, narrowed);
    return narrowed;
  };
  const noteProgress = new NoteRecoveryProgress({
    allows: source => (source.story === 'footnote' || source.story === 'endnote')
      && notePolicy?.allows(source.story, [source.storyInstance]) === true,
    charge: (source, units) => notePolicy?.chargeWork(source, units),
  });
  const acquireNoteColumnPartition: typeof acquireNoteColumnPartitionBase = (...args) => {
    const request = args[1];
    noteProgress.authorize(notePolicy?.failure(request.kind, request.referenceIds));
    try {
      const result = acquireNoteColumnPartitionBase(...args);
      if (result && notePolicy?.allows(request.kind, request.referenceIds)
        && !noteSourceAdvanced(args[2], result.nextCursor)) {
        notePolicy.fail(request.kind, request.referenceIds, new Error('Note recovery did not advance its source cursor'));
      }
      return result;
    }
    catch (error) {
      if (notePolicy) notePolicy.fail(request.kind, request.referenceIds, error);
      throw error;
    }
  };
  if (notePolicy) sessionNotePolicies.set(session, notePolicy);
  // WORD_FOOTNOTE_BENEATH_TEXT applies to positions acquired from sectPr.
  // A document-wide producer position still drives fallback diagnostics.
  const sectionFootnotePositions = input.noteLayoutSettings?.sectionFootnotePositions;
  const documentPosition = input.noteLayoutSettings?.footnotePosition ?? 'pageBottom';
  if (sectionFootnotePositions !== undefined || documentPosition !== 'pageBottom') {
    const sections = [input.initialSection, ...input.sequence.flatMap((entry) =>
      entry.kind === 'begin-section' ? [entry.section] : [])];
    const positions = new Map(sections.map((section, index) => [section.sectionOccurrenceId,
      sectionFootnotePositions === undefined ? documentPosition : sectionFootnotePositions[index] ?? 'pageBottom']));
    sessionFootnotePositions.set(session, positions);
    if (sectionFootnotePositions !== undefined) {
      const beneathText = new Set([...positions].flatMap(([id, position]) =>
        position === 'beneathText' ? [id] : []));
      if (beneathText.size > 0) sessionBeneathTextSections.set(session, beneathText);
    }
  }
  reserveSession = session;
  const registerPageStoryTables = () => {
    const { pageIndex } = state.flow;
    // The first pass opens a page without reserves, but all that places the
    // drawings of its header is known by then, so the body keeps clear of them
    // at once. A header or footer that also moves the body costs another pass,
    // and the drawings wait for it.
    if (reserves.length === 0 && !openedStoryDrawings.has(pageIndex) && previousPageContext?.pageIndex === pageIndex
      && bodiesAtStoryTables.get(input) !== 'ignored' && headerHasWrappedDrawing(services, previousPageContext)) {
      const measured = measurePageHeaderFooterReserve(session, previousPageContext,
        compat.headerFooterDisplayedExtent, undefined, storyReferencesOf(storyReferences, pageIndex));
      const movesBody = measured.top > 0 || measured.bottom > 0 || measured.tableExclusions !== undefined;
      const drawings = (movesBody ? undefined : measured.drawingExclusions) ?? [];
      openedStoryDrawings.set(pageIndex, drawings);
      if (drawings.length > 0 && !bodiesAtStoryTables.has(input)) bodiesAtStoryTables.set(input, 'met');
    }
    const tables = openedStoryTables.get(pageIndex);
    const drawings = openedStoryDrawings.get(pageIndex);
    if (tables || drawings) session.registerPageStoryTables?.(tables ?? [], drawings);
  };
  registerPageStoryTables();
  const recoveredFreshReserves = new Map<string, HeaderFooterReserve>();
  const freshPageExtent = (target: BodyPaginationState): number => {
    const owner = owners.get(target.flow.section.sectionOccurrenceId);
    if (!owner) {
      throw new Error(`Unknown body section ${target.flow.section.sectionOccurrenceId}`);
    }
    const nextPageIndex = target.flow.pageIndex + 1;
    let reserve: HeaderFooterReserve | undefined = reserves[nextPageIndex];
    if (reserves.length > 0 && notePolicy?.recovering && (!reserve
      || (target.flow.pageContentEndBlockPt <= target.flow.pageContentStartBlockPt
        && reserve.observedPage?.owner !== owner.sectionOccurrenceId))) {
      // On a covered page, the next section’s first page is also unseen for this section. Borrowing
      // its title-page header can move the section boundary back and forth.
      // Recovery can create destinations beyond the preceding reserve pass.
      // Zero there is the ordinary discovery input, not the fresh page's
      // capacity: using it can force a whole later note into a smaller actual
      // header/footer band and overlap its reference (§17.11.21). Only after
      // an established rejection, measure that unseen destination's own
      // stories; successful v0.89 executions keep their original fit inputs.
      const context = resolvePageStoryContext(owner, nextPageIndex,
        previousPageContext?.pageNumber, contentFirstAppearance.get(owner.sectionOccurrenceId), 'content');
      const key = JSON.stringify([owner.sectionOccurrenceId, nextPageIndex,
        context.firstPageOfSection, context.firstContentPageIndex, context.pageNumber]);
      reserve = recoveredFreshReserves.get(key);
      if (!reserve) {
        reserve = measurePageHeaderFooterReserve(session, context, compat.headerFooterDisplayedExtent, liftsFootnotes(input) ? 'measure' : undefined,
          storyReferencesOf(storyReferences, nextPageIndex));
        recoveredFreshReserves.set(key, reserve);
      }
    }
    const interval = pageBodyInterval(owner, nextPageIndex, reserve ?? { top: 0, bottom: 0 });
    // A same-page §17.18.77 region may begin below the physical body origin.
    // Fresh-page admission is governed by the next page's complete reserved
    // interval, not by that reduced current-page section band.
    return interval.blockEndPt - interval.blockStartPt;
  };
  /** The body extent of a fresh page that takes footnotes. A page not seen yet
   * is assumed to have the footer of this one. */
  const freshNotePageExtent = (target: BodyPaginationState): number => {
    const next = reserves[target.flow.pageIndex + 1];
    const lift = (next ?? openedReserves.get(target.flow.pageIndex))?.noteLift;
    return freshPageExtent(target) - (lift && !(next && lift.applied) ? lift.extentPt : 0);
  };
  // Producer page objects (never DOCX): their wrapping drawings register at
  // the opening prescan of their own page, whatever the flow. They depend on
  // the page index alone, so every pass registers them identically; they are
  // therefore not convergence reads (the recorded prescan holds only the
  // flow's anchors, which the destination plan reproduces).
  const pageObjectAnchors = new Map<number, PageStartAnchors[number][]>();
  for (const object of input.pageObjects ?? []) {
    const anchors = pageObjectAnchors.get(object.pageIndex) ?? [];
    for (const anchor of object.wrapAnchors) {
      anchors.push(Object.freeze({
        kind: 'drawing' as const,
        occurrenceId: anchor.occurrenceId,
        paragraphSource: anchor.paragraphSource,
      }));
    }
    pageObjectAnchors.set(object.pageIndex, anchors);
  }
  const pageOpeningDomains = new Map<number, string>();
  /** The anchors that are registered where the page of `target` opens,
   * whatever the flow: page objects, and the tables pinned on the page. */
  const pageOpeningAnchorsAt = (target: BodyPaginationState): PageStartAnchors => {
    const location = acquisitionLocation(target);
    const objects = pageObjectAnchors.get(location.pageIndex) ?? [];
    const tables = pageTables.page === location.pageIndex ? [...pageTables.pins.values()] : [];
    if (pageObjectAnchors.size === 0 && tables.length === 0) return Object.freeze([]);
    if (!pageOpeningDomains.has(location.pageIndex)) {
      pageOpeningDomains.set(location.pageIndex, location.flowDomainId);
    }
    return Object.freeze(pageOpeningDomains.get(location.pageIndex) === location.flowDomainId
      ? [...objects, ...tables.map((pin) => pin.anchor)] : []);
  };
  const pageStartAnchors = (
    target: BodyPaginationState,
    startIndex: number,
    scanBody = true,
  ): PageStartAnchors => {
    if (anchorDestinations !== null) {
      const location = acquisitionLocation(target);
      return plannedPageStartAnchors(anchorDestinations, location.pageIndex, location.flowDomainId);
    }
    // A page that only continues waiting note tails holds no body text, so
    // the body after it owns none of its anchors.
    if (!scanBody) return Object.freeze([]);
    const anchors: Array<Readonly<{
      kind: 'drawing'; occurrenceId: string; paragraphSource: SourceRef;
    }>> = [];
    for (let index = startIndex; index < input.sequence.length; index += 1) {
      const entry = input.sequence[index]!;
      if (entry.kind === 'authored-break' && entry.break !== 'column') break;
      if (entry.kind === 'begin-section' && entry.section.startType !== 'continuous') break;
      if (entry.kind !== 'body-block' || entry.block.kind !== 'paragraph') continue;
      if (index > startIndex && entry.block.pageBreakBefore) break;
      entry.block.pageOwnedAnchorOccurrenceIds?.forEach((occurrenceId) => anchors.push(
        Object.freeze({ kind: 'drawing', occurrenceId, paragraphSource: entry.block.source }),
      ));
    }
    return Object.freeze(anchors);
  };
  // Every read of the anchor-convergence carry, in pass order. A later pass
  // proves an anchor-line deferral against these reads, and the progressive
  // observer bounds stable pages with them.
  const anchorInputs: PageAnchorInputEvent[] = [];
  const frameObservations: PlacedFrameObservation[] = [];
  const frameAnchorObservations: FrameAnchorObservation[] = [];
  // The frame run whose anchor paragraph has not been accepted yet.
  let pendingFrameRun = null as Omit<FrameAnchorObservation, 'anchorPageIndex' | 'anchorFlowDomainId'> | null;
  const frameRunDeferred = (runKey: string): boolean => {
    if (!anchorDestinations) return false;
    const at = acquisitionLocation(state);
    const deferral = anchorDestinations.get(frameDeferralKey(runKey, at.pageIndex, at.flowDomainId));
    return deferral?.kind === 'frame-deferral';
  };
  const serializedAnchorInputs: string[] = [];
  let observedAnchorInputs = 0;
  const flushAnchorInputs = () => {
    while (observedAnchorInputs < anchorInputs.length) {
      const event = anchorInputs[observedAnchorInputs++]!;
      observer?.onPageAnchorInput?.(event);
    }
  };
  const recordAnchorInput = (event: PageAnchorInputEvent) => {
    anchorInputs.push(event);
    serializedAnchorInputs.push(serializeAnchorInput(event, pageStartAnchorsIdentity));
    // Page-local note trials may replace their live page. External anchor
    // observers receive only its accepted reads, immediately before closure.
    if (!pageLocalNotes) flushAnchorInputs();
  };
  // Page-owned anchors registered on the current physical page.
  let registeredAnchorPage = -1;
  const registeredAnchorKeys = new Set<string>();
  // Anchor-line deferrals applied on the current physical page.
  let deferralPage = -1;
  const appliedDeferralKeys = new Set<string>();
  // `word-text-table-earlier-line-push`: the text-anchored floating tables of
  // the live page that cover lines laid out before them.
  //
  // A table that is placed over earlier lines is pinned where it is, and the
  // page is laid out again from the first paragraph it covers with the pinned
  // box registered, so that those lines flow around it; its own measurement
  // then keeps the pinned place. When the lines it moved leave no room for the
  // flow to reach it in its column, or one of them ends past the column's end
  // (the first text of a column is placed there whatever its height), its pin
  // is released: the layout is repeated without it, and the table starts the
  // next column or page when the flow reaches it. Tables are pinned one at a
  // time, in document order, because the lines one of them moves move the
  // tables after it, and the last one pinned gives way first.
  //
  // A layout is repeated from a mark (FlowMark), a checkpoint taken before
  // each paragraph of the page, so that a page of many such tables costs as
  // much per table as a page of one, and what stands before the covered lines
  // keeps its place. Without a usable mark it is repeated from the page's
  // start, as after every other failure of a page.
  //
  // Termination: in each column a table is pinned at most once and released
  // at most once, and each repeated layout does one of the two, so the work is
  // bounded per table on the page, whatever the document's length. A layout
  // that holds pins and fails is repeated without any, and the page then pins
  // no table (dropTextTablePins): a pin never makes a page fail that lays out
  // without it.
  type PinnedTextTable = Readonly<{
    sourceIndex: number;
    flowDomainId: string;
    anchor: Extract<PageStartAnchors[number], { kind: 'floating-table' }>;
    /** Where the layout without this table is repeated from. */
    mark: FlowMark | undefined;
  }>;
  const textTables = {
    page: -1,
    pins: new Map<string, PinnedTextTable>(),
    /** The pinned tables that this layout of the page placed. */
    reached: new Set<string>(),
    /** The tables that start the next column, by `releaseKey`. */
    released: new Set<string>(),
    dropped: false,
    /** The paragraphs of the page that a layout can be repeated from. */
    marks: [] as FlowMark[],
  };
  const releaseKey = (table: string, flowDomainId: string): string => `${flowDomainId}\u0000${table}`;
  const textTablesOf = (pageIndex: number): typeof textTables => {
    if (textTables.page !== pageIndex) {
      textTables.page = pageIndex;
      textTables.pins.clear();
      textTables.reached.clear();
      textTables.released.clear();
      textTables.dropped = false;
      textTables.marks.length = 0;
    }
    return textTables;
  };
  const dropTextTablePins = (): boolean => {
    const tables = textTablesOf(state.flow.pageIndex);
    if (tables.pins.size === 0 || tables.dropped) return false;
    tables.pins.clear();
    tables.released.clear();
    tables.dropped = true;
    return true;
  };
  /** The lines of the live flow domain. */
  const placedLines = (flowDomainId: string) => state.pages.at(-1)!.accumulator.paint.flatMap(({ layer, node }) => (
    layer !== 'body' || node.kind !== 'paragraph' || !node.ordinaryFlow || node.flowDomainId !== flowDomainId ? []
      : (node.lines.length > 0 ? node.lines.map((line) => line.bounds) : [node.flowBounds])
        .map((bounds) => ({ bounds, sourceIndex: node.source.path[0]! }))
  ));
  /** Whether `pin` is the last pinned table of the page in body order: marks
   * taken before a later one was pinned do not hold it. */
  const isLastPin = (pin: PinnedTextTable): boolean =>
    [...textTables.pins.values()].every(({ sourceIndex }) => sourceIndex <= pin.sourceIndex);
  /** Releases the last table in body order that is pinned in the live column. */
  const releaseLastTextTable = (flowDomainId: string): never => {
    const [key, pin] = [...textTables.pins].filter(([, { flowDomainId: domain }]) => domain === flowDomainId)
      .reduce((last, entry) => (entry[1].sourceIndex > last[1].sourceIndex ? entry : last));
    const mark = isLastPin(pin) ? pin.mark : undefined;
    textTables.pins.delete(key);
    textTables.released.add(releaseKey(key, flowDomainId));
    throw new PinnedTablePageReplay(mark);
  };
  /** The table that the flow just placed: pins it when its box covers earlier
   * lines of its flow domain. A table that `divides` takes the column to its
   * end from them, not the rows alone that this column holds. */
  const settlePlacedTextTable = (table: SourceRef, divides: boolean): void => {
    if (!compat.textTableMovesEarlierLines || !canRecoverOnPage) return;
    // Vertical sections are unmeasured.
    if (activeRegion(state).writingMode !== 'horizontal-tb') return;
    const { pageIndex } = state.flow;
    const tables = textTablesOf(pageIndex);
    const key = sourceKey(table);
    if (pageTables.page === pageIndex && pageTables.pins.has(key)) return;
    const pinned = tables.pins.get(key);
    if (pinned) {
      tables.reached.add(key);
      const endPt = activeRegion(state).blockEndPt - state.footnoteReservePt;
      if (placedLines(pinned.flowDomainId).some(({ bounds: { yPt, heightPt } }) => (
        yPt >= pinned.anchor.bounds.yPt && !atMostWithinLayoutPrecision(yPt + heightPt, endPt)
      ))) releaseLastTextTable(pinned.flowDomainId);
      return;
    }
    if (tables.dropped || tables.released.has(releaseKey(key, acquisitionLocation(state).flowDomainId))) return;
    const { paint } = state.pages.at(-1)!.accumulator;
    const node = paint.at(-1)?.node;
    if (node?.kind !== 'table' || node.ordinaryFlow !== false || node.sectionFlowOwnership === 'page'
      || node.cellOwnerHost === true) return;
    const box = node.flowBounds;
    const covers = ({ xPt, yPt, widthPt, heightPt }: LayoutRect): boolean => (
      yPt < box.yPt + box.heightPt - FLOAT_OVERLAP_EPS && yPt + heightPt > box.yPt + FLOAT_OVERLAP_EPS
      && xPt < box.xPt + box.widthPt && xPt + widthPt > box.xPt
    );
    const earlierLines = placedLines(node.flowDomainId);
    const covered = earlierLines.filter(({ bounds }) => covers(bounds));
    if (covered.length === 0) return;
    // Text wraps on exact coordinates: a line that ends at the table's top but
    // for rounding must not meet the pinned box.
    const yPt = earlierLines.reduce((top, { bounds }) => {
      const endPt = bounds.yPt + bounds.heightPt;
      return endPt > top && endPt <= box.yPt + FLOAT_OVERLAP_EPS ? endPt : top;
    }, box.yPt);
    // A keepNext paragraph is placed with what follows it, so the layout is
    // repeated from the first of the paragraphs kept together.
    let at = tables.marks.findIndex(({ sourceIndex }) => sourceIndex === covered[0]!.sourceIndex);
    while (at > 0 && tables.marks[at - 1]!.keepNext) at -= 1;
    const pin: PinnedTextTable = Object.freeze({
      mark: tables.marks[at],
      sourceIndex: table.path[0]!,
      flowDomainId: node.flowDomainId,
      anchor: Object.freeze({
        kind: 'floating-table' as const,
        occurrenceId: bodyRootFloatingTablePlacementKey(table, pageIndex, 0, 0),
        tableSource: table,
        bounds: Object.freeze({
          ...box,
          yPt,
          heightPt: divides ? Math.max(box.heightPt, activeRegion(state).blockEndPt - yPt) : box.heightPt,
        }),
      }),
    });
    tables.pins.set(key, pin);
    throw new PinnedTablePageReplay(isLastPin(pin) ? pin.mark : undefined);
  };
  /** Before the flow leaves the live column: gives way when the flow did not
   * reach a table pinned in it. */
  const settleTextTablesBeforeColumnClose = (): void => {
    if (textTables.page !== state.flow.pageIndex || textTables.pins.size === 0) return;
    const { flowDomainId } = acquisitionLocation(state);
    if ([...textTables.pins].some(([key, pin]) => pin.flowDomainId === flowDomainId && !textTables.reached.has(key))) {
      releaseLastTextTable(flowDomainId);
    }
  };
  // `word-page-table-page-registration`: a floating table placed from the page
  // or its margins is an exclusion of its page.
  //
  // It is placed where the flow reaches it. When it meets what the page holds
  // already, it is pinned and the page is laid out again from its start with
  // it registered. If the flow reaches it on the page again, it stays; if not,
  // it is released: the page is laid out without it, and it starts the next
  // page. The last pinned table in body order gives way first.
  //
  // Termination: on a page each table is pinned at most once, given another
  // place at most once and released at most once, and a released table ends its
  // page, so a page is laid out at most twice per such table on it, plus
  // twice, for each place its columns and drawings take (forgetPagePins). Each
  // of these can make balances stale, which adds at most one layout per
  // balanced section and one for the tables that waited (waits). Only
  // the live page is read, so closed pages never change. A layout that holds
  // pins and fails is repeated without any (dropPageTablePins).
  const placedTables = pagePlacedTables(input);
  const pageTables = {
    page: -1,
    pins: new Map<string, Readonly<{
      sourceIndex: number;
      /** Placed from its anchor paragraph. */
      withAnchor: boolean;
      flowDomainId: string;
      /** The entry that must start on the page too (anchorEntryOf). */
      anchorEntryIndex: number;
      anchor: PinnedTextTable['anchor'];
    }>>(),
    /** The pinned tables that this layout of the page placed. */
    reached: new Set<string>(),
    /** The tables placed from their anchors that this layout did not pin. */
    unpinned: new Map<string, Readonly<{ table: SourceRef; node: TableLayout; entryIndex: number }>>(),
    moved: new Set<string>(),
    /** This layout left a table unpinned for the stale balances. */
    waits: false,
    released: null as string | null,
    dropped: false,
  };
  const pageTablesOf = (pageIndex: number): typeof pageTables => {
    if (pageTables.page !== pageIndex) {
      pageTables.page = pageIndex;
      pageTables.pins.clear();
      pageTables.reached.clear();
      pageTables.unpinned.clear();
      pageTables.moved.clear();
      pageTables.waits = false;
      pageTables.released = null;
      pageTables.dropped = false;
    }
    return pageTables;
  };
  /** The sections of the live page above `region` that reach below `topPt` are
   * balanced again: a table there wraps their columns, or no longer does. This
   * holds for the balances that this pass settled, not for those it was given. */
  const rebalanceColumns = (region?: PageSectionRegionInput, topPt = Number.NEGATIVE_INFINITY): void => {
    for (const above of state.pages.at(-1)!.accumulator.sectionRegions) {
      if (above === region) return;
      if (above.blockEndPt > topPt && balancedOnce.has(above.sectionOccurrenceId)) staleBalances.add(above.sectionOccurrenceId);
    }
  };
  const dropPageTablePins = (): boolean => {
    const tables = pageTablesOf(state.flow.pageIndex);
    if (tables.pins.size === 0 || tables.dropped) return false;
    tables.pins.clear();
    rebalanceColumns();
    tables.dropped = true;
    return true;
  };
  const releasePageTable = (key: string): never => {
    pageTables.pins.delete(key);
    pageTables.released = key;
    rebalanceColumns();
    throw new PinnedTablePageReplay();
  };
  /** The entry of the paragraph or table in the flow that a text-anchored
   * table is anchored to: the next one that takes a place in the flow. -1 when
   * a break or a section comes first, for the flow then reaches the anchor by
   * that break, not for want of room. */
  const anchorEntryOf = (tableEntryIndex: number): number => {
    for (let at = tableEntryIndex + 1; at < input.sequence.length; at += 1) {
      const entry = input.sequence[at]!;
      if (entry.kind === 'consume-source') continue;
      if (entry.kind === 'adjacent-table-group') return at;
      if (entry.kind !== 'body-block') return -1;
      const { block } = entry;
      if (block.kind === 'paragraph' ? !block.textFrameMember
        : !block.textAnchoredFloatingTable && !block.pageOwnedFloatingTable) return at;
    }
    return -1;
  };
  const pinPageTable = (key: string, table: SourceRef, node: TableLayout, entryIndex: number): void => {
    const withAnchor = node.sectionFlowOwnership !== 'page';
    const box = node.flowBounds;
    if (textTables.page === state.flow.pageIndex) textTables.pins.delete(key);
    // Text wraps on exact coordinates: a line that touches a table placed from
    // its anchor but for rounding must not meet the pinned box.
    const insetPt = withAnchor ? Math.min(TOUCHING_LINE_INSET_PT, box.heightPt / 2) : 0;
    pageTables.pins.set(key, Object.freeze({
      sourceIndex: table.path[0]!,
      withAnchor,
      flowDomainId: node.flowDomainId,
      anchorEntryIndex: withAnchor ? anchorEntryOf(entryIndex) : -1,
      anchor: Object.freeze({
        kind: 'floating-table' as const,
        occurrenceId: bodyRootFloatingTablePlacementKey(table, state.flow.pageIndex, 0, 0),
        tableSource: table,
        bounds: Object.freeze({ ...box, yPt: box.yPt + insetPt, heightPt: box.heightPt - 2 * insetPt }),
      }),
    }));
  };
  /** Before the columns of `region` are balanced for the first time: a table
   * placed from its anchor there over earlier text keeps its place, or is
   * placed again in the balanced columns (`word-page-table-page-registration`). */
  const settlePageTablesBeforeBalance = (region: PageSectionRegionInput): void => {
    if (pageTables.page !== state.flow.pageIndex || pageTables.dropped) return;
    const domains = new Set(region.section.columns.map((_, index) => bodyFlowDomainId(state.flow.pageIndex, region.id, index)));
    if (compat.marginTablePlacedAfterBalance) {
      for (const [key, pin] of pageTables.pins) {
        if (!pin.withAnchor || !domains.has(pin.flowDomainId)) continue;
        pageTables.pins.delete(key);
        pageTables.moved.delete(key);
        rebalanceColumns(region, pin.anchor.bounds.yPt);
      }
      return;
    }
    for (const [key, { table, node, entryIndex }] of pageTables.unpinned) {
      if (domains.has(node.flowDomainId) && textTables.page === state.flow.pageIndex && textTables.pins.has(key)) {
        pinPageTable(key, table, node, entryIndex);
      }
    }
  };
  /** The page-placed table that the flow just placed. */
  const settlePlacedPageTable = (table: SourceRef, entryIndex: number): void => {
    const key = sourceKey(table);
    const distances = placedTables.get(key);
    if (!distances || !canRecoverOnPage) return;
    const tables = pageTablesOf(state.flow.pageIndex);
    const { paint } = state.pages.at(-1)!.accumulator;
    const node = paint.at(-1)?.node;
    if (node?.kind !== 'table' || node.ordinaryFlow || node.cellOwnerHost === true
      || (node.sectionFlowOwnership !== 'page' && !compat.textTableMovesEarlierLines)) return;
    const box = node.flowBounds;
    const pinned = tables.pins.get(key);
    const withAnchor = node.sectionFlowOwnership !== 'page';
    if (pinned) {
      tables.reached.add(key);
      // Another float moved it, or notes cut it elsewhere, since it was pinned.
      const at = pinned.anchor.bounds;
      if (box.xPt >= at.xPt - FLOAT_OVERLAP_EPS && box.yPt >= at.yPt - FLOAT_OVERLAP_EPS
        && box.xPt + box.widthPt <= at.xPt + at.widthPt + FLOAT_OVERLAP_EPS
        && box.yPt + box.heightPt <= at.yPt + at.heightPt + FLOAT_OVERLAP_EPS
        && (pinned.withAnchor || tables.moved.has(key) || sameRect(at, box))) return;
      if (tables.moved.has(key)) releasePageTable(key);
      tables.moved.add(key);
    } else {
      if (tables.dropped) return;
      if (withAnchor) {
        tables.unpinned.set(key, { table, node, entryIndex });
        // The columns above it are not where they will be.
        if (staleBalances.size > 0) {
          tables.waits = true;
          return;
        }
        if (unbalancedRegions().some((region) => region !== state.pages.at(-1)!.accumulator.sectionRegions.at(-1))) return;
      }
      const meets = ({ xPt, yPt, widthPt, heightPt }: LayoutRect): boolean => (
        yPt < box.yPt + box.heightPt + distances.bottomPt && yPt + heightPt > box.yPt - distances.topPt
        && xPt < box.xPt + box.widthPt + distances.rightPt && xPt + widthPt > box.xPt - distances.leftPt
      );
      if (!paint.some(({ layer, node: earlier }) => layer === 'body' && earlier !== node
        && (earlier.kind === 'paragraph' || earlier.kind === 'table') && earlier.ordinaryFlow
        // `word-text-table-earlier-line-push` settles one placed from its
        // anchor paragraph with the lines of its own column.
        && (node.sectionFlowOwnership === 'page' || earlier.flowDomainId !== node.flowDomainId)
        && meets(earlier.flowBounds))) return;
    }
    pinPageTable(key, table, node, entryIndex);
    // One placed from the page wraps its own section too, which may have been
    // balanced before the flow reached it.
    rebalanceColumns(withAnchor ? state.pages.at(-1)!.accumulator.sectionRegions.at(-1) : undefined, box.yPt - distances.topPt);
    throw new PinnedTablePageReplay();
  };
  /** Before the live page closes: releases the last pinned table that the flow
   * did not reach on it, or whose anchor found no room on it: the page
   * overflows before the anchor starts. An anchor that the flow consumed took
   * its place here, whether or not it paints anything. */
  const settlePageTablesBeforePageClose = (overflows: boolean): void => {
    if (pageTables.page !== state.flow.pageIndex || pageTables.pins.size === 0) return;
    // The page is laid out again with balanced columns first.
    if (unbalancedRegions().length > 0 || staleBalances.size > 0) return;
    const live = currentEntryResume();
    const started = live.kind === 'paragraph' ? live.cursor?.boundary !== null
      : live.kind === 'table' && live.cursor !== undefined;
    const anchorLeaves = (anchorEntryIndex: number): boolean => overflows
      && (live.entryIndex < anchorEntryIndex || (live.entryIndex === anchorEntryIndex && !started));
    const last = [...pageTables.pins]
      .filter(([key, pin]) => !pageTables.reached.has(key) || anchorLeaves(pin.anchorEntryIndex))
      .sort(([, left], [, right]) => right.sourceIndex - left.sourceIndex)[0];
    if (last) releasePageTable(last[0]);
  };
  /** The tables pinned in the column that `at` is in, as page-start anchors. */
  const textTableAnchorsAt = (at: BodyAcquisitionLocation): PageStartAnchors => (
    textTables.page !== at.pageIndex ? []
      : [...textTables.pins.values()].filter((pin) => pin.flowDomainId === at.flowDomainId).map((pin) => pin.anchor)
  );
  const registerPageStartAnchors = (location: BodyAcquisitionLocation, anchors: PageStartAnchors): void => {
    if (!session.prescanPageAnchors) {
      throw new Error('Page-owned anchors require canonical prescan acquisition');
    }
    const delta = session.prescanPageAnchors({
      anchors,
      location,
      availableInlineExtentPt: location.availableBounds.widthPt,
      ...(uprightPinPage === location.pageIndex && uprightDrawingPins.size > 0
        ? { drawingPins: uprightDrawingPins } : {}),
    });
    if (delta) session.commitFlowRegistryDelta(delta);
  };
  const prescanPageAnchors = function* (
    target: BodyPaginationState,
    startIndex: number,
    scanBody = true,
  ): Generator<number, void, void> {
    if (anchorDestinations !== null && observer?.pageAnchorPlanPending) {
      const pageIndex = acquisitionLocation(target).pageIndex;
      while (observer.pageAnchorPlanPending(pageIndex)) yield target.pages.length;
    }
    const anchors = pageStartAnchors(target, startIndex, scanBody);
    const at = acquisitionLocation(target);
    // Recorded even when empty: a later pass that prescans anchors here
    // would change this flow domain.
    recordAnchorInput(Object.freeze({
      kind: 'prescan',
      pageIndex: at.pageIndex,
      flowDomainId: at.flowDomainId,
      anchors,
    }));
    if (registeredAnchorPage !== at.pageIndex) {
      registeredAnchorPage = at.pageIndex;
      registeredAnchorKeys.clear();
    }
    anchors.forEach((anchor) => registeredAnchorKeys.add(anchor.occurrenceId));
    // None is a read of the convergence carry: page objects depend on the page
    // alone, and pinned drawings and tables on this pass's own layout of it.
    const passAnchors = [...hostDrawingAnchorsAt(at), ...pageOpeningAnchorsAt(target), ...textTableAnchorsAt(at)];
    if (anchors.length === 0 && passAnchors.length === 0) return;
    registerPageStartAnchors(at, passAnchors.length === 0 ? anchors : Object.freeze([...anchors, ...passAnchors]));
  };
  // `word-later-anchor-earlier-line-wrap`, `word-host-anchor-line-deferral`:
  // the paragraph-relative drawings of the live page that also wrap lines
  // before their anchor, by acquisition occurrence.
  //
  // Such a drawing is placed where the flow reaches its anchor, when those
  // lines are laid out already. Before the page closes, the drawings found
  // are pinned at the place they have, and the page is laid out again from its
  // start with them registered. That tests them: one whose anchor stays on the
  // page stays pinned; one that gets another place there (§20.4.2.3) loses its
  // pin; and where the lines they moved push an anchor off the page,
  // the first pushed one in flow order is deferred, and the page is laid out
  // without it and ends above its anchor. The drawings after that one were
  // tested with it, so they are taken out first and it is tested alone.
  //
  // The decision reads the live page only, so a closed page never changes and
  // the work of a page does not depend on the length of the document.
  //
  // Termination: a drawing of the page is settled once (kept, lost or
  // deferred) and each test settles at least one or takes out the ones after
  // the first that failed, which the next test settles: at most three layouts
  // per drawing. Each of them can make the balance of every balanced section on
  // the page stale, which adds at most one layout per section
  // (settleStaleBalancesBeforePageClose), and the first balance of a section
  // starts the tests again. So with d such drawings and b balanced sections a
  // page is laid out at most 3d(b + 1) times for each of b + 1 starts. One
  // drawing below one balanced section takes four layouts. A layout that holds
  // pins and fails is repeated without any, and the page then tests none
  // (dropHostDrawingsAfterFailure).
  const hostDrawings = {
    page: -1,
    pins: new Map<string, PlacedHostDrawing>(),
    /** The pins that the live layout of the page tests. */
    tested: new Set<string>(),
    deferred: new Map<string, SourceRef>(),
    lost: new Set<string>(),
    dropped: false,
  };
  /** Off for a run without them, and for the notes after the body. */
  let settlesHostDrawings = canRecoverOnPage && hostDrawingRun.settles;
  const resetHostDrawings = (pageIndex: number): void => {
    hostDrawings.page = pageIndex;
    hostDrawings.pins.clear();
    hostDrawings.tested.clear();
    hostDrawings.deferred.clear();
    hostDrawings.lost.clear();
    hostDrawings.dropped = false;
  };
  /** WORD_HOST_ANCHOR_LINE_DEFERRAL holds in the live section. Vertical
   * sections are unmeasured. */
  const defersHostAnchors = (): boolean => compat.hostAnchorLineDeferral !== 'none'
    && activeRegion(state).writingMode === 'horizontal-tb';
  /** The paragraph's drawings whose anchor may not stand on the live page. */
  const hostAnchorsDeferredHere = (source: SourceRef): readonly string[] => (
    hostDrawings.page !== state.flow.pageIndex || hostDrawings.deferred.size === 0 ? []
      : [...hostDrawings.deferred].filter(([, paragraph]) => sourceKey(paragraph) === sourceKey(source)).map(([key]) => key));
  /** The pinned drawings registered in the column that `at` is in, as page-start anchors. */
  const hostDrawingAnchorsAt = (at: BodyAcquisitionLocation): PageStartAnchors => (
    hostDrawings.page !== at.pageIndex ? []
      : [...hostDrawings.pins.values()].filter((pin) => pin.registeredIn === at.flowDomainId)
        .map(({ occurrenceId, paragraphSource, carry }) => Object.freeze({
          kind: 'host-drawing' as const, occurrenceId, paragraphSource, carry,
        }))
  );
  const dropHostDrawingsAfterFailure = (): boolean => {
    if (hostDrawings.page !== state.flow.pageIndex || hostDrawings.dropped
      || (hostDrawings.pins.size === 0 && hostDrawings.deferred.size === 0)) return false;
    resetHostDrawings(state.flow.pageIndex);
    hostDrawings.dropped = true;
    return true;
  };
  /** Before the live page closes: settles the drawings that this layout of it
   * tested, and lays it out again while a drawing is left to test. */
  const settleHostDrawingsBeforePageClose = (): void => {
    // Balanced columns come first: they move the anchors.
    if (!settlesHostDrawings || unbalancedRegions().length > 0) return;
    const { pageIndex } = state.flow;
    if (hostDrawings.page !== pageIndex) resetHostDrawings(pageIndex);
    if (hostDrawings.dropped) return;
    const { pins, tested, deferred, lost } = hostDrawings;
    const nodes = state.pages.at(-1)!.accumulator.paint.flatMap(({ layer, node }) => (
      layer === 'body' && node.kind === 'paragraph' ? [node] : []));
    const defers = defersHostAnchors();
    let changed = false;
    let changedTopPt = Number.POSITIVE_INFINITY;
    if (pins.size > 0) {
      const placed = placedHostDrawings(nodes);
      const columns = finalizeLayoutPage(state.pages.at(-1)!.accumulator, CLOSED_PAGE_NUMBER, false)
        .sectionRegions.flatMap(({ flowDomainIds }) => flowDomainIds);
      const pushed = [...pins.keys()].filter((key) => !placed.has(key)).sort((left, right) => compareDrawingSourceOrder(
        left, pins.get(left)!.paragraphSource, right, pins.get(right)!.paragraphSource,
      ));
      const first = defers ? pushed.find((key) => tested.has(key)) ?? pushed[0] : undefined;
      const after = first === undefined ? [] : [...tested].filter((key) => key !== first && compareDrawingSourceOrder(
        first, pins.get(first)!.paragraphSource, key, pins.get(key)!.paragraphSource,
      ) < 0);
      for (const key of after) pins.delete(key);
      if (first !== undefined && after.length === 0) {
        deferred.set(first, pins.get(first)!.paragraphSource);
        pins.delete(first);
      }
      for (const [key, pin] of pins) {
        const at = placed.get(key);
        // The lines it moved can take its anchor to a later column. In an
        // earlier one it has another place. That happens to a drawing too tall
        // for the foot of its column, which moves on with its anchor line only
        // while it is not registered (word-host-float-bottom-margin-deferral):
        // it loses its pin, and the earlier column runs under it.
        if (at ? sameRect(at.bounds, pin.carry.bounds)
          && (defers ? columns.indexOf(at.flowDomainId) >= columns.indexOf(pin.flowDomainId) : at.flowDomainId === pin.flowDomainId)
          : defers) continue;
        pins.delete(key);
        lost.add(key);
        changed = true;
      }
      if (first !== undefined) changed = true;
      tested.clear();
      if (changed) changedTopPt = Number.NEGATIVE_INFINITY;
    }
    // A pin that ended shaped this layout: the next one finds the places.
    if (!changed) {
      const horizontal = state.pages.at(-1)!.accumulator.sectionRegions
        .every(({ section }) => sectionWritingMode(section) === 'horizontal-tb');
      for (const drawing of hostDrawingsOverEarlierLines(nodes, horizontal)) {
        const key = drawing.occurrenceId;
        if (pins.has(key) || lost.has(key) || deferred.has(key)) continue;
        pins.set(key, drawing);
        tested.add(key);
        hostDrawingRun.found = true;
        changedTopPt = Math.min(changedTopPt, drawing.carry.exclusionBounds.yPt);
      }
      if (tested.size === 0) return;
    }
    for (const region of state.pages.at(-1)!.accumulator.sectionRegions) {
      if (region.blockEndPt > changedTopPt && balancedOnce.has(region.sectionOccurrenceId)) {
        staleBalances.add(region.sectionOccurrenceId);
      }
    }
    forgetPagePins();
    throw new PinnedTablePageReplay();
  };
  /** Forgets the tables pinned on the live page, and the paragraphs and drop
   * caps that move whole there: they are found again around other drawings. */
  const forgetPagePins = (): void => {
    const { pageIndex } = state.flow;
    textTables.page = -1;
    uprightPinPage = -1;
    uprightPinsDroppedPage = -1;
    for (const [key, page] of uprightReleasedOnPage) if (page === pageIndex) uprightReleasedOnPage.delete(key);
    movesWholeWithNext.clear();
    dropCapsLeaving.clear();
  };
  /** The allocations of the live page, which are the last ones. */
  const liveAllocations = (page: ReturnType<typeof finalizeLayoutPage>): readonly BodyFlowAllocation[] => {
    const domains = new Set(page.sectionRegions.flatMap(({ flowDomainIds }) => flowDomainIds));
    let first = allocations.length;
    while (first > 0 && domains.has(allocations[first - 1]!.flowDomainId)) first -= 1;
    return allocations.slice(first);
  };
  /** The balance target that the live page shows for the columns of `region`. */
  const liveBalanceTarget = (region: PageSectionRegionInput): ReturnType<typeof continuousBalanceTarget> => {
    const { accumulator } = state.pages.at(-1)!;
    const regions = accumulator.sectionRegions;
    const incoming = regions[regions.indexOf(region) + 1]?.sectionOccurrenceId ?? '';
    if (owners.get(incoming)?.startType !== 'continuous') return null;
    const page = finalizeLayoutPage(accumulator, CLOSED_PAGE_NUMBER, false);
    return continuousBalanceTarget(
      input, { layout: { pages: [page], diagnostics: [] }, allocations: liveAllocations(page) },
      { outgoingSectionOccurrenceId: region.sectionOccurrenceId, incomingSectionOccurrenceId: incoming },
    );
  };
  /** Before the live page closes: takes the stale balances again, in source
   * order, and lays the page out again after each one that changes, or for the
   * tables that waited for them. */
  const settleStaleBalancesBeforePageClose = (): void => {
    for (const region of state.pages.at(-1)!.accumulator.sectionRegions) {
      const { sectionOccurrenceId } = region;
      if (!staleBalances.delete(sectionOccurrenceId)) continue;
      const before = balances.get(sectionOccurrenceId);
      const target = liveBalanceTarget(region);
      if (!before || before.targetPt === target?.targetPt) continue;
      if (target) balances.set(sectionOccurrenceId, target);
      else balances.delete(sectionOccurrenceId);
      forgetPagePins();
      throw new PinnedTablePageReplay();
    }
    staleBalances.clear();
    if (pageTables.page === state.flow.pageIndex && pageTables.waits) {
      forgetPagePins();
      throw new PinnedTablePageReplay();
    }
  };
  /** Balances the columns of a section that a continuous one follows on the
   * closing page. Only this page shows where both sections lie, and no earlier
   * page depends on it, so the page is laid out again from its start with the
   * target. One boundary is settled per layout, in source order: the sections
   * after it then lie where the balanced columns leave them. A section is
   * balanced once, and again only when a table or drawing that reaches it is
   * pinned or placed again or leaves the page, so the page ends after finitely
   * many layouts. */
  const settleBalanceBeforePageClose = (): void => {
    for (const region of unbalancedRegions()) {
      const { sectionOccurrenceId } = region;
      const target = liveBalanceTarget(region);
      if (target === null) continue;
      balances.set(sectionOccurrenceId, target);
      if (!balancedOnce.has(sectionOccurrenceId)) {
        settlePageTablesBeforeBalance(region);
        // The drawings are found again where the balanced columns leave them;
        // columns balanced again around a drawing leave it in place.
        resetHostDrawings(-1);
      }
      balancedOnce.add(sectionOccurrenceId);
      forgetPagePins();
      throw new PinnedTablePageReplay();
    }
  };
  const deferralContext: AnchorLineDeferralContext = Object.freeze({
    reads: serializedAnchorInputs,
  });
  /** Whether a proven anchor-line deferral (see anchor-line-deferral.ts)
   * sends the line anchoring `keys` past the current physical page. */
  const anchorLineDeferred = (keys: readonly string[]): boolean => {
    if (anchorLineDeferrals === null || keys.length === 0) return false;
    const pageIndex = state.flow.pageIndex;
    const keysId = anchorKeysId(keys);
    // A settled floor holds in every context, also against a stale
    // registration of the line's own anchors on this page.
    const floored = state.flow.pageHasContent && keys.some((key) => (
      (anchorLineDeferrals.get(anchorLineFloorKey(key))?.pageIndex ?? -1) > pageIndex
    ));
    if (!floored) {
      if (registeredAnchorPage === pageIndex && keys.some((key) => registeredAnchorKeys.has(key))) {
        return false;
      }
      if (deferralPage === pageIndex && appliedDeferralKeys.has(keysId)) return true;
      let proof: AnchorLineDeferralProof | undefined;
      for (const key of keys) {
        proof = anchorLineDeferrals.get(anchorLineDeferralKey(key, pageIndex));
        if (proof) break;
      }
      if (!proof || !anchorLineDeferralApplies(proof, keys, pageIndex, deferralContext)) return false;
    } else if (deferralPage === pageIndex && appliedDeferralKeys.has(keysId)) {
      return true;
    }
    if (deferralPage !== pageIndex) {
      deferralPage = pageIndex;
      appliedDeferralKeys.clear();
    }
    appliedDeferralKeys.add(keysId);
    recordAnchorInput(Object.freeze({
      kind: 'anchor-line-deferral',
      pageIndex,
      keys: Object.freeze([...keys].sort()),
    }));
    return true;
  };
  /** First line of `layout` that a proven deferral keeps off this page. */
  const deferredAnchorLineIndex = (layout: ParagraphLayout): number | undefined => {
    if (anchorLineDeferrals === null) return undefined;
    const keysByLine = pageOwnedAnchorKeysByLine(layout);
    for (let index = 0; index < keysByLine.length; index += 1) {
      if (anchorLineDeferred(keysByLine[index]!)) return index;
    }
    return undefined;
  };
  // The entry starts a page or column that automatic overflow opened for it,
  // and nothing has been placed there yet.
  const opensAutomaticColumn = (entryIndex: number): boolean => (
    automaticColumnStart?.entryIndex === entryIndex && automaticColumnStart.flow === state.flow);
  const opensAutomaticFlowRegion = (entryIndex: number): boolean => (
    (automaticPageStartEntryIndex === entryIndex && !state.flow.pageHasContent)
    || (automaticColumnStart?.atBodyTop === true && opensAutomaticColumn(entryIndex))
  );
  let capturePageCheckpoint: (entryIndex: number) => void = () => {};
  let beforeNotePageClose = () => {};
  let growPageStartBand = () => {};
  let resetNotePage = () => {};
  let placePendingFootnoteContinuations: () => void = () => {};
  // `word-vertical-section-upright-block-table`: the upright block tables of
  // the live page placed ahead of the flow reaching them, by table source key.
  //
  // A table is placed where the flow reaches it when everything before it is
  // laid out without it, and never moves afterwards. Two kinds of text laid
  // out before the table still have to flow around it: the strip that ends
  // where the table starts (planned with that strip's paragraph, below), and
  // the text of an earlier column that a multi-column section raises the
  // table over. A wrapped drawing anchored after the table and registered
  // when the page's layout started has to lie below the table, too. For
  // these the table's measurement returns a page pin
  // (uprightPagePin). The pins one layout of the page finds are registered
  // together: when the page closes it is laid out once more from its start
  // with them, and each table takes its pinned position in whichever column
  // the flow now reaches it. Library policy: a table pinned in the same
  // layout as an earlier one keeps the position it had before the earlier
  // pin moved text.
  //
  // A table placed ahead of the flow that the flow then does not reach on
  // its page (its own exclusion, raised over an earlier column, or a note
  // reserve moved what precedes it off the page) cannot keep that position.
  // Then the last such table in body order is released: the page is laid
  // out again without its pin, and when the flow reaches it on that page it
  // starts the next one (`word-vertical-section-upright-block-table`; the
  // other pins stay, so of two raised tables the later gives way).
  //
  // Termination: on each page a table (or row fragment) is pinned at most
  // once and a table released at most once, a released table asks for no
  // pin there, and each further layout of a page does at least one of the
  // two, so a page is laid out at most twice per table on it, plus once;
  // tables whose pins one layout finds share the next. A layout that holds
  // pins and fails drops every pin of the page and is laid out once more
  // without them, and the page asks for no pin again
  // (dropUprightPinsAfterFailure): a pin never makes a page fail that lays
  // out without it. A pin obstructs no table before it in body order
  // (upright-block-index.ts).
  // Pins are kept by table source key and fragment start, so each owner
  // segment of a table has its own.
  type UprightPagePin = {
    tableKey: string;
    /** Top-level body index of the table. */
    sourceIndex: number;
    registration: UprightBlockRegistration;
    consumed: boolean;
  };
  const uprightPinKey = (tableKey: string, fragmentStartKey: string): string => `${tableKey}|${fragmentStartKey}`;
  let uprightPinPage = -1;
  let uprightPins = new Map<string, UprightPagePin>();
  // Drawing pins of the live page, by acquisition occurrence.
  //
  // The text exclusion of a wrapped drawing positioned on the page is
  // registered when the page starts, before its paragraph is laid out. The
  // paragraph can then give it another geometry: it places the drawing
  // clear of a drawing of an earlier paragraph that is positioned from its
  // text and was not known at the start, or it fits the drawing's size to
  // its text. Text and tables laid out in between met the exclusion where
  // the drawing is not painted.
  //
  // Every layout of a page collects, for the drawings registered at its
  // start whose paragraphs it accepts, the geometry those paragraphs gave
  // them (AcquiredParagraphBlock.uprightDrawingPins). When any differs
  // from what was registered, the page is laid out once more when it
  // closes, for all of them together: each is registered at the start with
  // the geometry collected, and its paragraph places it exactly there
  // (pinnedAnchorFrames), so the registered and the painted geometry of a
  // pinned drawing cannot differ again. The tables that layout placed met
  // the stale exclusions, so its table pins are dropped and found again.
  //
  // Termination: a layout asks for this only when a drawing that is not
  // pinned yet differs, and that drawing is pinned afterwards for good, so
  // a page is laid out again at most once per drawing registered at its
  // start (once in all, unless the further layout brings a drawing to the
  // page that the earlier one did not accept there); after each, the table
  // pins are bounded as above.
  let uprightDrawingPins = new Map<string, UprightDrawingPin>();
  /** Collected by this layout of the live page; whether any differs. */
  let foundDrawingPins = new Map<string, UprightDrawingPin>();
  let drawingReplayPending = false;
  /** This layout of the live page found pins that are not registered yet. */
  let uprightReplayPending = false;
  /** The pins asked for on the live page, by pin key: each is asked for
   * once per page. Started anew with the page (uprightPinsOf). */
  let uprightPinnedOnce = new Set<string>();
  /** The page on which each released table was released, by table key. */
  const uprightReleasedOnPage = new Map<string, number>();
  const uprightReleasedHere = (tableKey: string): boolean =>
    uprightReleasedOnPage.get(tableKey) === state.flow.pageIndex;
  /** The page whose pins were dropped after its pinned layout failed. */
  let uprightPinsDroppedPage = -1;
  const uprightPinsDroppedHere = (): boolean => uprightPinsDroppedPage === state.flow.pageIndex;
  /** A layout of the live page that holds pins failed: the page is laid out
   * once more without any pin, and asks for none again, as a page whose
   * tables needed none. A pin never makes the layout fail where the layout
   * without it succeeds. */
  const dropUprightPinsAfterFailure = (): boolean => {
    if (!canRecoverOnPage || uprightPinPage !== state.flow.pageIndex
      || (uprightPins.size === 0 && uprightDrawingPins.size === 0)
      || uprightPinsDroppedHere()) return false;
    uprightPins = new Map();
    uprightDrawingPins = new Map();
    foundDrawingPins = new Map();
    drawingReplayPending = false;
    uprightReplayPending = false;
    uprightPinsDroppedPage = state.flow.pageIndex;
    return true;
  };
  const uprightPinsOf = (pageIndex: number): Map<string, UprightPagePin> => {
    if (uprightPinPage !== pageIndex) {
      uprightPinPage = pageIndex;
      uprightPins = new Map();
      uprightPinnedOnce = new Set();
      uprightDrawingPins = new Map();
      foundDrawingPins = new Map();
      drawingReplayPending = false;
      uprightReplayPending = false;
    }
    return uprightPins;
  };
  /** Keeps a plan for replays of the page, where it is registered from the
   * page's start as a pin: every table in its slot for good. */
  const retainUprightPlan = (
    tableKey: string,
    sourceIndex: number,
    registration: UprightBlockRegistration,
  ): void => {
    if (!canRecoverOnPage || uprightPinsDroppedHere()) return;
    uprightPinsOf(state.flow.pageIndex).set(uprightPinKey(tableKey, tableFragmentStartKey(undefined)), {
      tableKey,
      sourceIndex,
      registration: Object.freeze({
        ...registration,
        slots: Object.freeze(registration.slots.map((slot) =>
          Object.freeze({ ...slot, reserved: true, anyColumn: true, pinned: true }))),
      }),
      consumed: false,
    });
  };
  /** Before the live page closes: lays the page out again when this layout
   * of it found new pins, which are registered together, or when the flow
   * did not reach a table pinned for the page there. Then the last such
   * table in body order is released: the page is laid out without its pin,
   * and the table starts the next page when the flow reaches it on this one
   * (`word-vertical-section-upright-block-table`: a table whose place moves
   * the text before it off the page is placed on the next page, and a later
   * table gives way first). The other pins stay. */
  const settleUprightPinsBeforePageClose = (): void => {
    if (!canRecoverOnPage || uprightPinPage !== state.flow.pageIndex) return;
    if (drawingReplayPending) {
      // Pin every drawing this layout collected, and drop its table pins
      // with what was asked for them: they are found again against the
      // drawings where they lie.
      for (const [occurrenceId, pin] of foundDrawingPins) uprightDrawingPins.set(occurrenceId, pin);
      uprightPins = new Map();
      uprightPinnedOnce = new Set();
      throw new PinnedTablePageReplay();
    }
    let replay = uprightReplayPending;
    let released: UprightPagePin | null = null;
    for (const pin of uprightPins.values()) {
      if (!pin.consumed && (!released || pin.sourceIndex > released.sourceIndex)) released = pin;
    }
    if (released) {
      for (const [pinKey, pin] of uprightPins) {
        if (pin.tableKey === released.tableKey) uprightPins.delete(pinKey);
      }
      uprightReleasedOnPage.set(released.tableKey, state.flow.pageIndex);
      replay = true;
    }
    uprightReplayPending = false;
    if (replay) throw new PinnedTablePageReplay();
  };
  let settleAwaitedCutBeforeColumnClose = (): void => {};
  /** WORD_FOOTNOTES_OF_LINE_WAIT: whether a note that the live page (its
   * column) began with goes on after it although another of its lines has room
   * here, which its widow control left free. */
  const carriedNoteLeavesLineFree = (): boolean => {
    if (!compat.wordFootnotePageEnds || noteController || activeRegion(state).writingMode !== 'horizontal-tb'
      || state.footnoteReservePt <= 0) return false;
    const linePt = pendingFootnotes.at(0)?.cursor?.nextLinePt;
    return linePt !== undefined && linePt <= acquisitionLocation(state).availableBounds.heightPt + 1e-6;
  };
  const commitTransition = function* (
    transition: ReturnType<typeof applyAuthoredBreak>,
    nextEntryIndex: number,
    suppressFirstParagraphSpaceBefore = false,
    skipPageAnchorPrescan = false,
    scanBodyAnchors = true,
  ): Generator<number, void, void> {
    if (transition.state.pageIndex >= maxPages) {
      noteProgress.assertProgress();
      throw new Error(`Document page budget exceeded (${maxPages} pages)`);
    }
    const previousPageIndex = state.flow.pageIndex;
    const opensAutomaticPage = transition.events.some((event) => (
      event.type === 'next-page' && event.reason === 'overflow'
    ));
    if (transition.state.pageIndex !== previousPageIndex
      || transition.events.some((event) => event.type === 'next-column' || event.type === 'begin-section')) {
      settleAwaitedCutBeforeColumnClose();
      settleTextTablesBeforeColumnClose();
    }
    if (transition.state.pageIndex !== previousPageIndex) {
      settleUprightPinsBeforePageClose();
      settlePageTablesBeforePageClose(opensAutomaticPage);
      growPageStartBand();
      beforeNotePageClose();
      // The page tables wait for the stale balances.
      const waited = staleBalances.size > 0;
      settleStaleBalancesBeforePageClose();
      if (waited) settlePageTablesBeforePageClose(opensAutomaticPage);
      settleHostDrawingsBeforePageClose();
      settleBalanceBeforePageClose();
      flushAnchorInputs();
    }
    const previousFlowDomainId = acquisitionLocation(state).flowDomainId;
    // A continuous section's balance target can end a column above the
    // region end (word-automatic-column-top-spacing).
    const outgoingColumnCutByBalance = activeBlockEndPt(state) < activeRegion(state).blockEndPt;
    const opensSamePageRegion = (placement: 'same-page-block' | 'same-page-column'): boolean => transition.events.some((event) => (
      event.type === 'begin-section' && 'placement' in event && event.placement === placement
    ));
    const opensSamePageColumnRegion = opensSamePageRegion('same-page-column');
    const opensSamePageBlockRegion = opensSamePageRegion('same-page-block');
    noteProgress.chargePageSequenceCopy(state.pages.length);
    const transitioned = commitPageFlowTransition(state, transition, factory);
    // Opening can request reserve refinement without committing a new page.
    // Let that existing convergence signal run before judging a completed
    // recovery attempt; an actual empty-page transition still fails here.
    if (transition.state.pageIndex !== previousPageIndex) noteProgress.closePage();
    state = transitioned;
    state = setBodyBalanceTarget(state, balanceTargetFor(state));
    if (state.flow.pageIndex !== previousPageIndex) {
      automaticPageStartEntryIndex = opensAutomaticPage && suppressFirstParagraphSpaceBefore
        ? nextEntryIndex
        : null;
      automaticColumnStart = null;
      const nextLocation = acquisitionLocation(state);
      session.resetPageAcquisition(nextLocation);
      registerPageStoryTables();
      resetNotePage();
      capturePageCheckpoint(nextEntryIndex);
      if (!skipPageAnchorPrescan) yield* prescanPageAnchors(state, nextEntryIndex, scanBodyAnchors);
      // The closed page's unfinished footnotes, before the new page takes them.
      footnotesCarriedFromClosedPage = pendingFootnotes.snapshot();
      placePendingFootnoteContinuations();
    } else {
      const nextLocation = acquisitionLocation(state);
      // A modern common note area spans every body column; its band
      // closes with the page, after the reference transaction resolves.
      if (nextLocation.flowDomainId !== previousFlowDomainId && !noteController) noteProgress.assertProgress();
      session.moveAcquisitionCursor(nextLocation);
      // WORD_PER_COLUMN_FOOTNOTE_BANDS: a new column owns its own note band;
      // continuations of the previous column's notes open it.
      if (nextLocation.flowDomainId !== previousFlowDomainId
        && (perColumnFootnoteBands() || pageHasColumnFootnoteBands(state.flow.pageIndex))) {
        state = setBodyFootnoteReserve(state, footnoteReserveForActiveBand());
        if (perColumnFootnoteBands()) placePendingFootnoteContinuations();
      }
      // §17.18.77 keeps the physical page but opens a distinct flow domain.
      // The outgoing source scan intentionally stopped at the section mark, so
      // acquire incoming page-owned wrap authority before its first paragraph.
      if (opensSamePageColumnRegion) {
        yield* prescanPageAnchors(state, nextEntryIndex);
      } else if (opensSamePageBlockRegion) {
        // The scan where the page opened runs through continuous sections; only
        // the plan registers drawings where their region opens.
        yield* prescanPageAnchors(state, nextEntryIndex, anchorDestinations !== null);
      } else if (nextLocation.flowDomainId !== previousFlowDomainId) {
        const opening = [
          ...(defersHostAnchors() ? hostDrawingAnchorsAt(nextLocation) : []), ...textTableAnchorsAt(nextLocation),
        ];
        if (opening.length > 0) registerPageStartAnchors(nextLocation, Object.freeze(opening));
      }
      // Only the overflow call sites pass suppressFirstParagraphSpaceBefore,
      // so an authored column break or a same-page section start never opens
      // an automatic column start; nor does a column ended by balancing. Only
      // a column top that is the page's body top drops the space before: a
      // region that a continuous section opened below earlier content on the
      // page keeps what the space after in the column above did not give.
      automaticColumnStart = suppressFirstParagraphSpaceBefore
        && !opensSamePageColumnRegion
        && !outgoingColumnCutByBalance
        && transition.events.some((event) => event.type === 'next-column')
        ? Object.freeze({
            entryIndex: nextEntryIndex, flow: state.flow,
            atBodyTop: state.flow.regionStartBlockPt <= state.flow.pageContentStartBlockPt,
          })
        : null;
    }
    // Such a note has the page alone.
    if (scanBodyAnchors && carriedNoteLeavesLineFree() && (state.flow.pageIndex !== previousPageIndex
      || (perColumnFootnoteBands() && transition.events.some((event) => event.type === 'next-column')))) {
      yield* commitTransition(
        perColumnFootnoteBands() ? advanceColumnOrPage(state.flow, 'overflow')
          : advanceToPage(state.flow, state.flow.section, 'overflow'),
        nextEntryIndex, suppressFirstParagraphSpaceBefore, skipPageAnchorPrescan,
      );
    }
  };
  const footnoteIdsByPage = new Map<number, Set<string>>();
  const footnoteReserveByPage = new Map<number, number>();
  const footnoteLayoutsByPage = new Map<number, NoteLayout[]>();
  // Note recovery facts for progressive publication (`notePublicationPageLimit`).
  let footnotesCarriedFromClosedPage: PendingNoteQueueSnapshot<FootnoteCursor> | null = null;
  // The notes whose tails WORD_PAGE_SECTION_AFTER_FOOTNOTE_TAILS laid out
  // before the section of each `begin-section` entry, from page
  // `fromPageIndex` on, and the first page of that section. No page
  // checkpoint owns them: a replayed tail page adds to its entry's record,
  // and a replay of the section's start writes it again.
  type DrainedFootnotes = {
    readonly fromPageIndex: number;
    readonly ids: ReadonlySet<string>; pageIndex: number;
  };
  const drainedFootnotesBySection = new Map<number, DrainedFootnotes>();
  // The same records indexed by note id, so admission reads only the records
  // of the notes it is asked about.
  const drainedSectionsByNote = new Map<string, Set<number>>();
  const forgetDrainedFootnotes = (entryIndex: number): void => {
    const drained = drainedFootnotesBySection.get(entryIndex);
    if (drained === undefined) return;
    drainedFootnotesBySection.delete(entryIndex);
    for (const id of drained.ids) {
      const sections = drainedSectionsByNote.get(id);
      sections?.delete(entryIndex);
      if (sections?.size === 0) drainedSectionsByNote.delete(id);
    }
  };
  const recordDrainedFootnotes = (entryIndex: number, drained: DrainedFootnotes): void => {
    forgetDrainedFootnotes(entryIndex);
    drainedFootnotesBySection.set(entryIndex, drained);
    for (const id of drained.ids) {
      let sections = drainedSectionsByNote.get(id);
      if (sections === undefined) drainedSectionsByNote.set(id, sections = new Set());
      sections.add(entryIndex);
    }
  };
  /** A drained note was printed whole before its section: no reference from
   * that section's first page on starts it again. */
  const drainedFootnoteAt = (id: string, pageIndex: number): boolean => {
    for (const entryIndex of drainedSectionsByNote.get(id) ?? []) {
      const drained = drainedFootnotesBySection.get(entryIndex)!;
      if (drained.pageIndex >= 0 && pageIndex >= drained.pageIndex) return true;
    }
    return false;
  };
  const footnoteQueryPages = new Map<string, number>();
  let endnoteFlowStartPage = Number.POSITIVE_INFINITY;
  const permissionsAtPassStart = notePolicy?.permissionCount ?? 0;
  /**
   * The published prefix must be one every later pass reproduces (#2113).
   * Recovery grants a footnote its permission at the page that rejects it,
   * and every later pass applies it wherever that note's permission is read:
   * its reference admission (even on a page the reference was deferred
   * from), reserve, continuation and note-area choices. Each footnote spans
   * from the first page that read its permission or holds its reference or a
   * fragment to the last such page, unbounded while it continues past the
   * last closed page, has no closed reference yet, was permitted during this
   * pass, or is referenced again by an entry not yet processed (a permission
   * covers every occurrence). A span crossing the limit can still change at or after it,
   * reject there, and change its earlier pages, so the limit drops to the
   * span's start, repeatedly. Endnote recovery acts only in the
   * document-end flow, so publication stops at that flow's first page. Only
   * publication timing depends on this bound.
   */
  let processedEntries = 0;
  const notePublicationPageLimit: NotePublicationLimit = (pageIndexLimit) => {
    const spans = new Map<string, { first: number; last: number }>();
    const extend = (id: string, pageIndex: number) => {
      const span = spans.get(id);
      if (!span) spans.set(id, { first: pageIndex, last: pageIndex });
      else { span.first = Math.min(span.first, pageIndex); span.last = Math.max(span.last, pageIndex); }
    };
    for (const [id, pageIndex] of footnoteQueryPages) extend(id, pageIndex);
    for (const [pageIndex, ids] of footnoteIdsByPage) for (const id of ids) extend(id, pageIndex);
    for (const [pageIndex, notes] of footnoteLayoutsByPage) {
      for (const note of notes) extend(note.source.storyInstance, pageIndex);
    }
    const live = state.flow.pageIndex;
    const closedReference = new Set<string>();
    for (const [pageIndex, ids] of footnoteIdsByPage) if (pageIndex < live) ids.forEach(id => closedReference.add(id));
    const unbounded = new Set(footnotesCarriedFromClosedPage
      ? pendingFootnotes.entries(footnotesCarriedFromClosedPage).map(note => note.id) : []);
    // A later reference to the same footnote may still be rejected.
    for (const { id, entryIndex } of input.repeatedFootnoteLastEntries ?? []) {
      if (entryIndex >= processedEntries) unbounded.add(id);
    }
    for (const { kind, id } of notePolicy?.permittedSince(permissionsAtPassStart) ?? []) {
      if (kind === 'footnote') unbounded.add(id);
    }
    for (const [id, span] of spans) {
      if (unbounded.has(id) || !closedReference.has(id)) span.last = Number.POSITIVE_INFINITY;
    }
    let limit = Math.min(pageIndexLimit, endnoteFlowStartPage);
    // Descending starts compute the closure in one sweep: after lowering,
    // every previously visited span starts at or beyond the new limit.
    // Repeated unsorted scans would be quadratic for a chain of notes
    // continuing onto the next note's reference page.
    for (const span of [...spans.values()].sort((a, b) => b.first - a.first)) {
      if (span.first < limit && span.last >= limit) limit = span.first;
    }
    return limit;
  };
  let liveNoteLayoutsById = new Map<string, NoteLayout[]>();
  // Non-zero source-cut shifts of committed continued tails, by page and note
  // (FootnotePartition.hostShiftPt; footnoteBandPlan).
  const footnoteHostShiftsByPage = new Map<number, Map<string, number>>();
  // The notes a closed page left unfinished, in band order, each with the
  // cursor its unpainted suffix starts at; null: a note that has not started
  // (its reference lies on a page that could not hold its first line and
  // could not move, admitPageStartNotes). A page works on the front of the
  // queue only (pending-note-queue.ts).
  const pendingFootnotes = new PendingNoteQueue<FootnoteCursor>();
  // `word-vertical-section-upright-block-table`: the one-column page whose
  // start admitPageStartNotes has decided the note band of.
  let oneColumnStartPage: number | null = null;
  /** Whether the section that owns the live page's notes has one column. */
  const pageNotesOwnedByOneColumn = (): boolean =>
    (mode15NoteOwner ?? acquisitionLocation(state)).section.columns.length === 1;
  /** Whether a note that has not started waits for the next page. */
  const deferredNoteHeadPending = (): boolean => pendingFootnotes.hasUnstarted;
  /** Whether a reference on the live page left a note, or its rest, to the next one
   * (the last in the queue; what a closed page left is not behind it). */
  const splitsFootnoteBeforeNextPage = (): boolean => {
    const last = pendingFootnotes.size === 0 || noteController || !compat.wordFootnotePageEnds
      ? undefined : pendingFootnotes.at(pendingFootnotes.size - 1);
    return last !== undefined
      && !(footnotesCarriedFromClosedPage && pendingFootnotes.waitedAt(footnotesCarriedFromClosedPage, last.id));
  };
  /** WORD_SPLIT_FOOTNOTE_ENDS_TEXT on the live page. */
  const splitFootnoteEndsText = (): boolean => splitsFootnoteBeforeNextPage()
    && activeRegion(state).writingMode === 'horizontal-tb'
    && (activeRegion(state).section.columns.length <= 1 || perColumnFootnoteBands());
  let noteController: PageNoteController | undefined;
  let mode15NoteOwner: BodyAcquisitionLocation | undefined;
  // The normative WW8 override keeps only reference-free following text on
  // this physical page. Mode15 is the measured later-reference exception.
  let continuousSectionNotePage: number | null = null;
  let modernFootnoteAdmission: (ids: readonly string[], mandatoryUnit: boolean) => boolean | undefined = () => undefined;
  let openModernIncomingNotes: () => boolean = () => false;
  // WORD_PER_COLUMN_FOOTNOTE_BANDS: below compatibility mode 15 each column of
  // a multi-column region owns the note band of the references it paints;
  // otherwise the page owns one band. Band ids double as note containers.
  const footnoteIdsByBand = new Map<string, Set<string>>();
  const footnoteReserveByBand = new Map<string, number>();
  let pageBandKeys = new Set<string>();
  const retainBandReserve = (band: string, reservePt: number) => {
    pageBandKeys.add(band);
    footnoteReserveByBand.set(band, reservePt);
  };
  const pageFootnoteBandId = (pageIndex: number) => `notes:page:${pageIndex}`;
  const perColumnFootnoteBands = (): boolean => wordPerColumnFootnoteBandsApply(
    compat,
    activeRegion(state).columns.length,
  );
  const activeFootnoteBandId = (): string => {
    const pageBand = pageFootnoteBandId(state.flow.pageIndex);
    return perColumnFootnoteBands()
      ? `${pageBand}:band:${activeRegion(state).id}:${state.flow.columnIndex}`
      : pageBand;
  };
  // Column band reserves by page, so a flow-domain change reads only its page.
  const columnBandReservesByPage = new Map<number, Map<string, number>>();
  const pageHasColumnFootnoteBands = (pageIndex: number): boolean =>
    columnBandReservesByPage.has(pageIndex);
  /** The reserve of the active flow domain: the page band plus its own
   * column band, or for a page-wide domain below column bands, the deepest. */
  const footnoteReserveForActiveBand = (): number => {
    const pageBand = pageFootnoteBandId(state.flow.pageIndex);
    const wide = footnoteReserveByBand.get(pageBand) ?? 0;
    if (perColumnFootnoteBands()) return wide + (footnoteReserveByBand.get(activeFootnoteBandId()) ?? 0);
    let deepest = 0;
    for (const reservePt of columnBandReservesByPage.get(state.flow.pageIndex)?.values() ?? []) {
      deepest = Math.max(deepest, reservePt);
    }
    return wide + deepest;
  };
  const bandHasFootnotes = (band: string): boolean => (footnoteIdsByBand.get(band)?.size ?? 0) > 0;
  // Pages whose note band opens with a committed incoming tail: real
  // retained lines of a note continued from an earlier page, placed before
  // any body (placePendingFootnoteContinuations). Not a newly referenced note,
  // a notice, a separator-only band or a carried line-free paragraph.
  const incomingTailPages = new Set<number>();
  const recoveryAllowed = (kind: 'footnote' | 'endnote', ids: readonly string[]) => {
    if (kind === 'footnote') {
      const pageIndex = state.flow.pageIndex;
      for (const id of ids) {
        footnoteQueryPages.set(id, Math.min(footnoteQueryPages.get(id) ?? pageIndex, pageIndex));
      }
    }
    return noteOverflowAllowed(services, kind, ids);
  };
  const assertAdmission = (ids: readonly string[], reservePt: number, chargePt: number) => {
    if (recoveryAllowed('footnote', ids)) {
      noteProgress.authorize(notePolicy?.failure('footnote', ids));
      return;
    }
    try { assertFreshPageFootnoteAdmission(reservePt, chargePt, freshNotePageExtent(state)); }
    catch (error) {
      if (!(error instanceof FootnoteAdmissionOverflowError)) throw error;
      throw new NoteOverflowRecoveryRequired('footnote', ids, error);
    }
  };
  const partitionNote = createFootnotePartitioner(note =>
    recoveryAllowed(note.source.story as 'footnote' | 'endnote', [note.source.storyInstance]),
    (source, units) => notePolicy?.chargeWork(source, units), compat.wordFootnotePageEnds);
  const partitionFootnote: typeof partitionNote = (...args) => {
    const note = args[0];
    const kind = note.source.story as 'footnote' | 'endnote';
    const ids = [note.source.storyInstance];
    noteProgress.authorize(notePolicy?.failure(kind, ids));
    try {
      const result = partitionNote(...args);
      if (result && notePolicy?.allows(kind, ids) && !noteSourceAdvanced(args[1], result.nextCursor)) {
        notePolicy.fail(kind, ids, new Error('Note recovery did not advance its source cursor'));
      }
      return result;
    }
    catch (error) {
      if (notePolicy) notePolicy.fail(kind, ids, error);
      throw error;
    }
  };
  // Continuation notice (ECMA-376 §17.18.33): a producer's reserved story or
  // the ordinary DOCX footnote story. The story is acquired through the
  // ordinary story contract only when a fragment actually continues; its
  // definition is shared, its occurrence page-owned.
  const continuationNotice = input.noteLayoutSettings?.reservedSeparatorRoles?.footnote?.continuationNotice
    ?? input.noteLayoutSettings?.footnoteContinuationNotice;
  const continuationNoticeFor = (
    location: BodyAcquisitionLocation,
    inlineExtentPt: number,
    pendingCarriesNotice = false,
    independentArea = false,
  ): ContinuationNoticeProvider | undefined => {
    if (!continuationNotice?.paragraph || continuationNotice.paragraph.hidden) return undefined;
    // One notice per page: a page that already reserved it (committed, or
    // in an earlier reference-line plan of the fragment being admitted)
    // lends it to the new band-final note at commit instead of charging a
    // second reserve.
    // A column band (WORD_PER_COLUMN_FOOTNOTE_BANDS) owns its own notice.
    const band = activeFootnoteBandId();
    if (!independentArea && footnoteLayoutsByPage.get(state.flow.pageIndex)
      ?.some((note) => note.trailing && note.flowDomainId === band)) return undefined;
    if (pendingCarriesNotice) return undefined;
    return () => {
      if (!session.layoutStory) throw new Error('A footnote continuation notice requires story layout');
      const bounds = {
        xPt: location.availableBounds.xPt,
        yPt: 0,
        widthPt: inlineExtentPt,
        heightPt: location.section.geometry.pageHeight,
      };
      const story = session.layoutStory({
        source: continuationNotice.root,
        pageIndex: state.flow.pageIndex,
        section: location.section,
        container: { id: `notes:page:${state.flow.pageIndex}:notice`, kind: 'footnote', bounds },
      });
      return noteSeparatorOccurrence(continuationNotice, story, bounds);
    };
  };
  type FootnoteAdmission = Readonly<{
    ids: readonly string[];
    layouts: readonly NoteLayout[];
    reservePt: number;
    continuations: readonly Readonly<{ id: string; cursor: FootnoteCursor | null }>[];
  }>;
  const deferredFootnotes = (ids: readonly string[]): FootnoteAdmission => Object.freeze({
    ids, layouts: Object.freeze([]), reservePt: 0,
    continuations: Object.freeze(ids.map(id => ({ id, cursor: null }))),
  });
  // §17.18.77 observes committed references even when their measured reserve is zero;
  // footnoteReservePt remains only the page-local geometry charge.
  const hasFootnoteReferenceOnPage = (pageIndex: number): boolean => (
    (footnoteIdsByPage.get(pageIndex)?.size ?? 0) > 0
  );
  /** WORD_SPACE_AFTER_ABOVE_FOOTNOTES: whether the space after a paragraph
   * that ends here must fit. `notes`: the footnotes it refers to;
   * `noteAbove`: what is placed with it refers to one. A paragraph that can
   * end a page above its last lines gives its `lines` from this page on. */
  const spaceAfterMustFit = (
    entryIndex: number, paragraph: BodyParagraphSourceInput, notes: number, noteAbove = false,
    lines?: ParagraphLayout['lines'],
  ): boolean => {
    if (compat.spaceAfterAboveFootnotes === 'none' || paragraph.keepNext) return false;
    const otherNote = noteAbove || state.footnoteReservePt > 0 || hasFootnoteReferenceOnPage(state.flow.pageIndex);
    if (compat.spaceAfterAboveFootnotes === 'page') {
      if (notes === 0 && !otherNote) return false;
    } else {
      // The first of the lines that end the paragraph together.
      let last = (lines?.length ?? 1) - 1;
      if (lines && paragraph.keepLines) last = 0;
      else if (lines && paragraph.widowControl) while (last > 0 && widowLegalLineEnd(last, lines.length) === lines.length) last -= 1;
      if (last === 0 ? notes !== 1 || otherNote : footnoteIdsInRetainedLines(lines!.slice(last)).length === 0) return false;
    }
    if (activeRegion(state).section.columns.length > 1 || activeRegion(state).writingMode !== 'horizontal-tb') return false;
    let at = entryIndex + 1;
    while (input.sequence[at]?.kind === 'consume-source') at += 1;
    const next = input.sequence[at];
    if (next?.kind === 'begin-section') return false;
    return !(paragraph.contextualSpacing && next?.kind === 'body-block' && next.block.kind === 'paragraph'
      && contextualSpacingDropsAfter(paragraph, next.block));
  };
  const modernAdmissionResult = (ids: readonly string[], accepted: boolean): FootnoteAdmission => Object.freeze({
    ids: Object.freeze([...ids]), layouts: Object.freeze([]), continuations: Object.freeze([]),
    reservePt: accepted ? 0 : Number.MAX_VALUE,
  });
  /** The new notes `ids` of one line or row in `capacityPt`. Where the last
   * one cannot start there, an earlier one ends the page and those behind it
   * wait (WORD_FOOTNOTES_OF_LINE_WAIT). */
  const admitFootnotesInOrder = (
    ids: readonly string[], inlineExtentPt: number, capacityPt: number,
    pending: PendingFootnotes = NO_PENDING_FOOTNOTES, extent: FootnotePartitionExtent = 'largest',
  ): FootnoteAdmission => {
    const all = footnoteAdmissionForIds(ids, inlineExtentPt, capacityPt, pending, extent);
    if (atMostWithinLayoutPrecision(all.reservePt, capacityPt)
      || (!compat.footnotesOfLineWait && pageCanGainSpaceByRelocating())) return all;
    let reached = 0;
    for (let usedPt = 0; reached < all.layouts.length; reached += 1) {
      usedPt += all.layouts[reached]!.advancePt;
      if (usedPt > capacityPt) break;
    }
    // The first note that goes past the end of the page, cut, or the ones before it.
    for (const count of [reached + 1, reached]) {
      if (count === 0 || count >= all.ids.length) continue;
      const head = footnoteAdmissionForIds(all.ids.slice(0, count), inlineExtentPt, capacityPt, pending, extent);
      if (atMostWithinLayoutPrecision(head.reservePt, capacityPt)) {
        return Object.freeze({ ...head, ids: all.ids, continuations: Object.freeze([
          ...head.continuations, ...deferredFootnotes(all.ids.slice(count)).continuations]) });
      }
    }
    return all;
  };
  /** Whole-note admission for every reference in a slice (no partition). */
  const footnoteAdmission = (
    candidate: ParagraphLayout | TableLayout,
    inlineExtentPt: number,
    retainedReferenceIds?: readonly string[],
  ): FootnoteAdmission => {
    const ids = retainedReferenceIds ?? footnoteIdsInRetainedSlice(candidate);
    let whole = footnoteAdmissionForIds(ids, inlineExtentPt);
    // Not notes that the page turned down: admitted in order they would take no
    // room, and their references would stay on the page without them.
    if (recoveryAllowed('footnote', ids) && whole.reservePt > freshNotePageExtent(state) && services.allowFootnoteContinuation === true
      && !noteController?.turnsDown(ids)) {
      whole = admitFootnotesInOrder(ids, inlineExtentPt, Math.max(0,
        additionalFootnoteReserveCapacityPt() - candidate.advancePt));
    }
    return whole;
  };
  /** The notes `ids` laid out from their start for the active note band;
   * `firstOnPage`: the first of them opens the band (and has its separator). */
  const acquireFootnoteHeads = (
    ids: readonly string[],
    inlineExtentPt: number,
    firstOnPage: boolean,
    /** The band's inline room beside upright tables
     * (uprightFootnoteBandInlineSpan), in place of the column's. */
    inlineSpan?: FootnoteInlineSpan,
    /** The block room the page has for these notes, where it is known. */
    roomPt?: number,
  ): readonly NoteLayout[] => {
    if (ids.length === 0) return Object.freeze([]);
    if (!session.layoutNotes) throw new Error('Footnote layout requires a note-capable layout session');
    const location = acquisitionLocation(state);
    const plannedTopsPt = reserves[state.flow.pageIndex]?.footnoteTopsPt;
    const noteLocation = mode15NoteOwner?.section.columns.length === 1 ? mode15NoteOwner : location;
    const noteInlineExtentPt = mode15NoteOwner?.section.columns.length === 1
      ? mode15NoteOwner.availableBounds.widthPt : inlineExtentPt;
    const layoutNotes = session.layoutNotes.bind(session);
    const layoutIn = (span: FootnoteInlineSpan) => layoutNotes({
      kind: 'footnote',
      referenceIds: Object.freeze([...ids]),
      pageIndex: state.flow.pageIndex,
      section: noteLocation.section,
      ...(plannedTopsPt ? { plannedTopsPt } : {}),
      container: {
        id: activeFootnoteBandId(),
        kind: 'footnote',
        bounds: { xPt: span.xPt, yPt: 0, widthPt: span.widthPt, heightPt: noteLocation.section.geometry.pageHeight },
      },
      firstOnPage,
    });
    if (inlineSpan) return layoutIn(inlineSpan);
    const column = { xPt: noteLocation.availableBounds.xPt, widthPt: noteInlineExtentPt };
    const natural = layoutIn(column);
    const storyTables = openedStoryTables.get(state.flow.pageIndex);
    if (!storyTables || !compat.headerFooterTextWrapsTables) return natural;
    // WORD_BODY_TABLE_AT_STORY_TABLE (4): the notes take the room beside a
    // story table that reaches their band. A table that leaves less than the
    // least room of an upright table's band there, or whose narrowed notes the
    // page cannot hold, keeps the notes over it.
    const bandEndPt = state.flow.pageContentEndBlockPt;
    const bandStartPt = bandEndPt - state.footnoteReservePt
      - natural.reduce((sum, note) => sum + note.advancePt, 0);
    const met = storyTables.map(({ exclusionBounds }) => exclusionBounds).filter((bounds) =>
      bounds.yPt < bandEndPt && bounds.yPt + bounds.heightPt > bandStartPt
      && bounds.xPt < column.xPt + column.widthPt && bounds.xPt + bounds.widthPt > column.xPt);
    const leastRoomPt = location.section.grid.kind === 'none'
      ? WORD_UPRIGHT_TABLE_LEAST_ROOM_BELOW_NO_GRID_PT : WORD_UPRIGHT_TABLE_LEAST_ROOM_BELOW_PT;
    const widest = widestFreeSpan(met, column);
    const span = met.length === 0 ? null : uprightFootnoteBandInlineSpan(met, column, leastRoomPt)
      ?? (widest.widthPt >= leastRoomPt ? widest : null);
    const narrowed = span ? layoutIn(span) : natural;
    return narrowed.reduce((sum, note) => sum + note.advancePt, 0)
      > (roomPt ?? bandEndPt - state.flow.pageContentStartBlockPt - state.footnoteReservePt) ? natural : narrowed;
  };
  /** `pending` summarises earlier reference-line plans of the fragment being
   * admitted (maintained incrementally by their owner): their notes are not
   * re-acquired, and they already own the page's separator band and any
   * continuation notice. */
  const footnoteAdmissionForIds = (
    retainedReferenceIds: readonly string[],
    inlineExtentPt: number,
    availableReservePt?: number,
    pending: PendingFootnotes = NO_PENDING_FOOTNOTES,
    extent: FootnotePartitionExtent = 'largest',
    inlineSpan?: FootnoteInlineSpan,
  ): FootnoteAdmission => {
    const committed = footnoteIdsByPage.get(state.flow.pageIndex) ?? new Set<string>();
    const pendingIds = pending.ids;
    // A note that waits from a closed page is not admitted again by a later
    // reference to it: it prints once, where the queue reaches it (#2384).
    // Only the queue as this page found it counts; a tail this page's own
    // trial queued belongs to a reference the page may still lay out again.
    const carried = footnotesCarriedFromClosedPage;
    // Nor is a note whose tail was laid out before the section, on the
    // section's pages (WORD_PAGE_SECTION_AFTER_FOOTNOTE_TAILS).
    const ids = [...new Set(retainedReferenceIds)]
      .filter((id) => !committed.has(id) && !pendingIds.has(id)
        && !(carried && pendingFootnotes.waitedAt(carried, id))
        && !drainedFootnoteAt(id, state.flow.pageIndex));
    const location = acquisitionLocation(state);
    if (ids.length > 0 && continuousSectionNotePage === state.flow.pageIndex) {
      return Object.freeze({ ids: Object.freeze(ids), layouts: Object.freeze([]),
        continuations: Object.freeze([]), reservePt: Number.MAX_VALUE });
    }
    // Notes start in reference order: while a note that has not started
    // waits for the next page (admitPageStartNotes), no later note starts
    // on this one. Its reference moves to the next page with it.
    if (ids.length > 0 && deferredNoteHeadPending() && !noteController?.has(ids)) {
      return Object.freeze({ ids: Object.freeze(ids), layouts: Object.freeze([]),
        continuations: Object.freeze([]), reservePt: Number.MAX_VALUE });
    }
    if (ids.length > 0) {
      const modern = modernFootnoteAdmission(ids, pending.joinsUnit === true);
      if (modern !== undefined) return modernAdmissionResult(ids, modern);
    }
    if (ids.length > 0 && !session.layoutNotes) {
      throw new Error('Footnote layout requires a note-capable layout session');
    }
    const layouts = acquireFootnoteHeads(ids, inlineExtentPt,
      !bandHasFootnotes(activeFootnoteBandId()) && pendingIds.size === 0, inlineSpan, availableReservePt);
    const continuations: Array<Readonly<{ id: string; cursor: FootnoteCursor }>> = [];
    const admittedLayouts = layouts.map((note, index) => {
      if (services.allowFootnoteContinuation !== true
        || availableReservePt === undefined || index !== layouts.length - 1) return note;
      const precedingPt = layouts.slice(0, index).reduce((sum, preceding) => sum + preceding.advancePt, 0);
      const capacityPt = Math.max(0, availableReservePt - precedingPt);
      let partition = partitionFootnote(note, null, capacityPt,
        extent === 'minimum' ? undefined : continuationNoticeFor(location, inlineExtentPt, pending.carriesNotice),
        extent);
      if (recoveryAllowed('footnote', [note.source.storyInstance])
        && !partition && !state.flow.pageHasContent && pendingIds.size === 0 && index === 0) {
        partition = partitionFootnote(note, null, capacityPt,
          continuationNoticeFor(location, inlineExtentPt, pending.carriesNotice), 'overflow');
      }
      if (partition?.nextCursor) {
        continuations.push(Object.freeze({ id: note.source.storyInstance, cursor: partition.nextCursor }));
        return partition.fragment;
      }
      return note;
    });
    return Object.freeze({
      ids: Object.freeze(ids),
      layouts: Object.freeze(admittedLayouts),
      reservePt: admittedLayouts.reduce((sum, note) => sum + note.advancePt, 0),
      continuations: Object.freeze(continuations),
    });
  };
  const commitFootnotes = (
    ids: readonly string[],
    layouts: readonly NoteLayout[],
    continuations: FootnoteAdmission['continuations'] = [],
    /** The end of a placed block that the flow does not count. */
    contentEndPt = 0,
  ) => {
    if (noteController) {
      let actual = footnoteIdsByPage.get(state.flow.pageIndex);
      if (!actual) footnoteIdsByPage.set(state.flow.pageIndex, actual = new Set());
      ids.forEach(id => actual!.add(id));
      const band = pageFootnoteBandId(state.flow.pageIndex);
      let bandIds = footnoteIdsByBand.get(band);
      if (!bandIds) footnoteIdsByBand.set(band, bandIds = new Set());
      ids.forEach(id => bandIds!.add(id));
      pageBandKeys.add(band);
      noteController.committed(ids, state.flow.pageContentEndBlockPt
        - Math.max(contentEndPt, committedFootnoteContentEndPt()));
      for (const id of ids) for (const note of liveNoteLayoutsById.get(id) ?? []) {
        noteProgress.retainNote(note);
      }
      return;
    }
    let retained = footnoteIdsByPage.get(state.flow.pageIndex);
    if (!retained) {
      retained = new Set<string>();
      footnoteIdsByPage.set(state.flow.pageIndex, retained);
    }
    ids.forEach((id) => retained!.add(id));
    const band = activeFootnoteBandId();
    let bandIds = footnoteIdsByBand.get(band);
    if (!bandIds) footnoteIdsByBand.set(band, bandIds = new Set<string>());
    ids.forEach((id) => bandIds!.add(id));
    const retainedLayouts = footnoteLayoutsByPage.get(state.flow.pageIndex) ?? [];
    // Reusable full-note acquisition may have first been requested during a
    // rejected admission on another page. Intact notes need destination
    // ownership too; fragmented notes already project only their admitted lines.
    const ownedLayouts = services.allowFootnoteContinuation !== true
      ? layouts.map(note => recoveryAllowed('footnote', [note.source.storyInstance]) ? destinationOwnedNote(note) : note)
      : layouts.map(destinationOwnedNote);
    retainedLayouts.push(...ownedLayouts);
    ownedLayouts.forEach(note => noteProgress.retainNote(note));
    // §17.18.33: the page's one continuation notice ends its note band. A note
    // committed after the carrier takes the already-reserved notice; a later
    // continuing partition on this page reserves none (continuationNoticeFor).
    // The notice and its reserve stay inside the band that reserved them.
    const bandIndexes = retainedLayouts.flatMap((note, index) => note.flowDomainId === band ? [index] : []);
    const carriers = bandIndexes.filter((index) => retainedLayouts[index]!.trailing);
    if (carriers.length > 1) throw new Error('A page note band owns exactly one continuation notice');
    const carrierIndex = carriers[0];
    const lastIndex = bandIndexes.at(-1)!;
    if (carrierIndex !== undefined && carrierIndex !== lastIndex) {
      const moved = moveContinuationNotice(retainedLayouts[carrierIndex]!, retainedLayouts[lastIndex]!);
      retainedLayouts[carrierIndex] = moved.carrier;
      retainedLayouts[lastIndex] = moved.receiver;
    }
    footnoteLayoutsByPage.set(state.flow.pageIndex, retainedLayouts);
    // The retained note band sums individual advances in document order.
    // Adding independently summed reference groups changes floating-point
    // association and can disagree with that exact geometry authority.
    state = addPageFootnoteReserves(state, layouts.map(note => note.advancePt));
    let bandReservePt = footnoteReserveByBand.get(band) ?? 0;
    let pageReservePt = footnoteReserveByPage.get(state.flow.pageIndex) ?? 0;
    for (const note of layouts) {
      bandReservePt += note.advancePt;
      pageReservePt += note.advancePt;
    }
    retainBandReserve(band, bandReservePt);
    if (band !== pageFootnoteBandId(state.flow.pageIndex)) {
      let pageBands = columnBandReservesByPage.get(state.flow.pageIndex);
      if (!pageBands) columnBandReservesByPage.set(state.flow.pageIndex, pageBands = new Map());
      pageBands.set(band, bandReservePt);
    }
    // The page's retained note advances in commit order (the page invariant).
    footnoteReserveByPage.set(state.flow.pageIndex, pageReservePt);
    continuations.forEach(({ id, cursor }) => pendingFootnotes.push(Object.freeze({ id, cursor })));
  };
  // `word-vertical-section-upright-block-table`: how far the page's content
  // reaches along the block axis for its footnotes.
  //
  // An upright block table adds no flow advance, so the flow position does
  // not say how far the page is occupied: the far block edge of every
  // upright box on the page does, with the box of the table (or tables) a
  // decision is about to place (`candidateUprightEnd`). Every decision about
  // a footnote band reads the occupied extent from here: the notes of a
  // paragraph, of a table, of a run of tables, of the tables planned with a
  // paragraph, and the keep-with-next look-ahead.
  //
  // Invariant, for a one-column section: no upright box and no line shares
  // block extent with the footnote band of its page, unless nothing can
  // move. What cannot fit moves to the next page: a paragraph whose notes
  // would reach a placed table, a table (with the tables that run on from
  // it) whose box would reach its own notes or the page's. The tables that
  // start a page cannot move; the band of that page is decided for them as
  // a whole (admitPageStartNotes). A multi-column section never
  // moves a table and lets a table's box and its note share the page (both
  // in the rule): there the boxes do not count.
  let candidateUprightEnd: Readonly<{ pageIndex: number; endPt: number }> | null = null;
  // `word-vertical-section-upright-block-table`: the run of upright tables
  // that starts the page (body indices up to `lastSourceIndex`), which none
  // of its tables can leave.
  let pageStartRun: Readonly<{ pageIndex: number; lastSourceIndex: number }> | null = null;
  // The note band of the live page's start, as admitPageStartNotes rebuilds
  // it: the notes carried to the page (`carried`, with the cursors they had
  // when it opened), the notes its start has referred to since
  // (`referenceIds`), and how many note fragments the page held after the
  // last of them (`ownedCount`: the page holds no fragment but these while
  // that is still its count).
  let pageStartBand: Readonly<{
    pageIndex: number;
    band: string;
    /** The queue of carried notes as the page found it. */
    open: PendingNoteQueueSnapshot<FootnoteCursor>;
    /** The carried notes a part of which the page held when it opened. */
    openedIds: readonly string[];
    referenceIds: readonly string[];
    ownedCount: number;
  }> | null = null;
  const uprightOccupiedEndPt = (): number => {
    // A page without upright blocks, every page of a horizontal section
    // among them, answers from the two values alone.
    const occupiedPt = Math.max(
      session.uprightOccupiedBlockEndPt?.() ?? Number.NEGATIVE_INFINITY,
      candidateUprightEnd?.pageIndex === state.flow.pageIndex ? candidateUprightEnd.endPt : Number.NEGATIVE_INFINITY,
    );
    if (occupiedPt === Number.NEGATIVE_INFINITY) return occupiedPt;
    return activeRegion(state).section.columns.length !== 1 ? Number.NEGATIVE_INFINITY : occupiedPt;
  };
  /** Whether an upright box ending at `boxEndPt`, not registered yet, would
   * reach the footnote band of the page once the notes `referenceIds` are
   * admitted (their reserve is at least `knownReservePt`). The one test for
   * a box that is about to be placed: the tables planned with a paragraph,
   * and the table a keep set ends with. False in a multi-column section and
   * when there is no note to admit. */
  const uprightBoxReachesNotes = (
    boxEndPt: number,
    referenceIds: readonly string[],
    knownReservePt: number,
    inlineExtentPt: number,
  ): boolean => {
    if (activeRegion(state).section.columns.length !== 1) return false;
    const reservePt = referenceIds.length === 0 ? knownReservePt : Math.max(
      knownReservePt, footnoteAdmissionForIds([...new Set(referenceIds)], inlineExtentPt).reservePt,
    );
    return reservePt > 0 && !atMostWithinLayoutPrecision(
      boxEndPt, activeBlockEndPt(state) - state.footnoteReservePt - reservePt,
    );
  };
  /** The end of the positioned tables above the active note band. */
  const positionedTableEndPt = (): number => {
    const ends = state.pages.at(-1)?.positionedTableEnds;
    if (!ends) return Number.NEGATIVE_INFINITY;
    const flowDomainId = perColumnFootnoteBands() ? acquisitionLocation(state).flowDomainId : undefined;
    return Math.max(...ends.map((end) => flowDomainId === undefined || end.flowDomainId === flowDomainId
      ? end.endPt : Number.NEGATIVE_INFINITY));
  };
  /** The deepest committed content a growing note band must not cover: the
   * active column alone for a column band, every column for a page band,
   * the positioned tables (positionedTableEndPt) and the upright boxes of the
   * page (uprightOccupiedEndPt). Only a band
   * laid out below the upright tables, in strips that start past them,
   * shares their block range (admitPageStartNotes). */
  const committedFootnoteContentEndPt = (): number => Math.max(
    perColumnFootnoteBands() ? state.flow.cursorBlockPt : state.flow.deepestColumnBlockPt,
    uprightOccupiedEndPt(),
    positionedTableEndPt(),
  );
  /** The part of a note carried to this page that `capacityPt` holds, from
   * `cursor` (null: a note that has not started, from its start).
   * `firstOnPage`: it opens the page's note band. A band-dependent tail is
   * acquired with this page's planned band, as a head is
   * (acquireFootnoteHeads); the plan already includes its cut. */
  // The note bands of vertical sections keep a part the continuation notice
  // does not fit after without it (acquireNoteColumnPartition).
  const NOTICELESS_RETRY = Object.freeze({});
  const footnoteReferencePageIndexOf = (id: string): number | undefined => {
    let first: number | undefined;
    for (const [pageIndex, ids] of footnoteIdsByPage) {
      if (pageIndex < (first ?? state.flow.pageIndex) && ids.has(id)) first = pageIndex;
    }
    return first;
  };
  const acquireCarriedNote = (
    id: string,
    cursor: FootnoteCursor | null,
    capacityPt: number,
    firstOnPage: boolean,
    notice?: ContinuationNoticeProvider,
    extent?: FootnotePartitionExtent,
    inlineSpan?: FootnoteInlineSpan,
  ): FootnotePartition | null => {
    if (!session.layoutNotes) throw new Error('Footnote continuation requires note layout');
    const location = acquisitionLocation(state);
    const plannedTopsPt = reserves[state.flow.pageIndex]?.footnoteTopsPt;
    return acquireNoteColumnPartition(session, {
      kind: 'footnote',
      referenceIds: Object.freeze([id]),
      pageIndex: state.flow.pageIndex,
      section: location.section,
      ...(plannedTopsPt ? { plannedTopsPt } : {}),
      container: {
        id: activeFootnoteBandId(),
        kind: 'footnote',
        bounds: {
          xPt: inlineSpan?.xPt ?? location.availableBounds.xPt,
          yPt: 0,
          widthPt: inlineSpan?.widthPt ?? location.availableBounds.widthPt,
          heightPt: location.section.geometry.pageHeight,
        },
      },
      firstOnPage,
      referencePageIndexOf: footnoteReferencePageIndexOf,
      ...(cursor ? { continuing: true } : {}),
    }, cursor, capacityPt, partitionFootnote, notice, extent, undefined,
    activeRegion(state).writingMode === 'horizontal-tb' ? undefined : NOTICELESS_RETRY);
  };
  /** Commits the part of a carried note the page keeps; what is left of the
   * note goes back to the front of the queue with its caller. */
  const commitCarriedNote = (id: string, partition: FootnotePartition) => {
    commitFootnotes([id], [partition.fragment]);
    if (partition.hostShiftPt !== 0) {
      let shifts = footnoteHostShiftsByPage.get(state.flow.pageIndex);
      if (!shifts) footnoteHostShiftsByPage.set(state.flow.pageIndex, shifts = new Map());
      shifts.set(noteBandKey(partition.fragment.flowDomainId, id), partition.hostShiftPt);
    }
    // The partitioner also carries a line-free paragraph on its own (an
    // empty paragraph keeps its spacing, ownership and cursor), so a
    // non-null fragment can hold no line. The carried-tail class was
    // observed only with real retained note lines; an empty-only, notice or
    // separator-only band does not ground it.
    if (partition.fragment.story.blocks.some(block => block.kind === 'paragraph' && block.lines.length > 0)) {
      incomingTailPages.add(state.flow.pageIndex);
    }
  };
  placePendingFootnoteContinuations = () => {
    if (pendingFootnotes.size === 0) return;
    // A carried tail may first expose an oversized unit during any page
    // opening, including endnote flow. Acquire before committing, and retry
    // only the failed note/area here; no caller may lose the cleared queue.
    for (;;) {
      try { if (openModernIncomingNotes()) return; break; }
      catch (error) { if (!notePolicy?.recover(error)) throw error; }
    }
    const open = pendingFootnotes.snapshot();
    const location = acquisitionLocation(state);
    const heldBefore = footnoteLayoutsByPage.get(state.flow.pageIndex)?.length ?? 0;
    // The notes the page reaches, from the front of the queue: `left` is
    // what is left of them. The notes behind them are not touched.
    let reached = 0;
    const left: Array<Readonly<{ id: string; cursor: FootnoteCursor | null }>> = [];
    const openedIds: string[] = [];
    for (;;) {
      const pending = pendingFootnotes.at(reached);
      if (!pending) break;
      const { id, cursor } = pending;
      const capacityPt = Math.max(0, activeBlockEndPt(state)
        - state.footnoteReservePt - committedFootnoteContentEndPt());
      let partition: FootnotePartition | null;
      for (;;) {
        try {
          // A part that fits the room left but not with the continuation
          // notice after it is kept without the notice
          // (acquireNoteColumnPartition).
          partition = acquireCarriedNote(id, cursor, capacityPt,
            perColumnFootnoteBands()
              ? !bandHasFootnotes(activeFootnoteBandId())
              : !hasFootnoteReferenceOnPage(state.flow.pageIndex),
            continuationNoticeFor(location, location.availableBounds.widthPt),
            recoveryAllowed('footnote', [id]) && !hasFootnoteReferenceOnPage(state.flow.pageIndex) ? 'overflow' : undefined);
        } catch (error) {
          if (notePolicy?.recover(error)) continue;
          throw error;
        }
        if (!partition && !hasFootnoteReferenceOnPage(state.flow.pageIndex)) {
          const error = new NoteOverflowRecoveryRequired('footnote', [id],
            new NoteCapacityExceededError('footnote', state.flow.pageIndex, `notes:page:${state.flow.pageIndex}`));
          if (notePolicy?.recover(error)) continue;
          throw error;
        }
        break;
      }
      // Library continuation policy: an earlier retained fragment can use
      // this page's capacity without making a later source cursor invalid.
      // That note and its following peers keep their place in the queue for
      // the next page; no empty fragment or extra separator/notice reserve
      // is emitted. A first fresh-band miss above must authorize recovery or
      // raise its original error; it cannot defer through equivalent empty
      // pages.
      if (!partition) break;
      commitCarriedNote(id, partition);
      openedIds.push(id);
      reached += 1;
      if (partition.nextCursor) {
        // Notes are printed in order: a line that the widow control of this
        // one leaves free holds no later one (WORD_FOOTNOTES_OF_LINE_WAIT).
        left.push(Object.freeze({ id, cursor: partition.nextCursor }));
        break;
      }
    }
    pendingFootnotes.replacePrefix(reached, left);
    // The page opens with these notes alone: its start is not laid out yet
    // (admitPageStartNotes, called with no reference).
    if (heldBefore === 0) {
      pageStartBand = Object.freeze({
        pageIndex: state.flow.pageIndex,
        band: activeFootnoteBandId(),
        open,
        openedIds: Object.freeze(openedIds),
        referenceIds: Object.freeze([]),
        ownedCount: footnoteLayoutsByPage.get(state.flow.pageIndex)?.length ?? 0,
      });
    }
  };
  /** Lays the waiting note tails out on following pages of the active
   * section, with no body text, until none is left. Those pages prescan
   * their page objects but no body anchors (`scanBodyAnchors`). */
  const drainPendingFootnotes = function* (nextEntryIndex: number): Generator<number, void, void> {
    // The closing page's band may still take what waits
    // (growPageStartBand), so no page opens for notes it holds.
    growPageStartBand();
    while (pendingFootnotes.size > 0) {
      yield* commitTransition(
        // A column band continues in the next column of the page first
        // (WORD_PER_COLUMN_FOOTNOTE_BANDS).
        perColumnFootnoteBands()
          ? advanceColumnOrPage(state.flow, 'overflow')
          : advanceToPage(state.flow, state.flow.section, 'overflow'),
        nextEntryIndex,
        false,
        false,
        false,
      );
      // Text-only tail transitions have no anchor prescan to suspend them.
      // Publish a safe page draft/checkpoint after each admitted note fragment,
      // so slicing and cancellation do not wait for the entire remaining note.
      observer?.onPageDrafts?.(state.pages);
      yield state.pages.length;
    }
  };
  // §17.11.21 / §17.18.34 assign each note to the physical page that paints
  // its reference. Growing that page-wide band must not clip a deeper column
  // that the immutable paginator has already committed.
  const additionalFootnoteReserveCapacityPt = (): number => Math.max(
    0,
    activeBlockEndPt(state)
      - state.footnoteReservePt
      - committedFootnoteContentEndPt(),
  );
  const footnoteReserveInvadesCommittedPageContent = (reservePt: number): boolean => (
    reservePt > additionalFootnoteReserveCapacityPt()
  );
  type PageStartNoteAdmission = FootnoteAdmission & Readonly<{
    /** The band the page's start takes in place of the one it holds
     * (`owned`), or adds to it: its carried notes in order, each with the
     * part this page holds (null: none of it), and every note its start
     * refers to. */
    band?: Readonly<{
      owned: boolean;
      /** The queue of carried notes as the page found it (`owned`). */
      open: PendingNoteQueueSnapshot<FootnoteCursor> | null;
      /** The carried notes on the page, from the front of that queue. */
      carried: readonly Readonly<{ id: string; partition: FootnotePartition }>[];
      referenceIds: readonly string[];
    }>;
  }>;
  /**
   * `word-vertical-section-upright-block-table`: the footnote band of a page
   * whose start cannot move. The start is the run of upright tables the page
   * begins with (pageStartRun), rows a table continues with included: none
   * of them can leave the page, and they add no flow advance, so their notes
   * cannot be made room for by moving anything. This is the one place that
   * decides that band, and it decides the whole band each time the start
   * places something more (`referenceIds`: the notes of the fragment being
   * placed and of the tables and kept rows planned with it; `intact`: those
   * notes admitted whole), so the outcome does not depend on the order in
   * which the start's fragments were reached.
   *
   * Inputs, in band order:
   *   1. the notes carried to the page, from the cursors they had when it
   *      opened (when the page opened, they were placed alone, each as far
   *      as the page's room went);
   *   2. every note the start refers to on this page, in reference order;
   *   3. the note area: the room past the start's boxes and, only where
   *      that cannot hold the first unit of every note, the strips below
   *      the upright tables the band meets
   *      (`word-vertical-section-upright-footnote-band`), or, with none to
   *      meet, as much of the page's block extent over the boxes as those
   *      units need;
   *   4. the separators each note is laid out with (the first note of the
   *      band carries the separator or, continuing, the continuation
   *      separator) and the document's continuation notice.
   *
   * Procedure:
   *   - Notes that all fit whole in the room past the boxes are placed
   *     whole; nothing else changes.
   *   - A note's first unit is the least a cut keeps of it: its first line
   *     or, where it starts with a table, that table's first row, with the
   *     separator the note carries. A note the partitioner divides only
   *     under note overflow recovery (one that holds a table) is granted
   *     that recovery when the page cannot place it whole past the boxes.
   *   - In band order, a note is on the page while its first unit fits the
   *     page's block extent after the first units before it. The first note
   *     of the band always is (a unit taller than a page's whole note area
   *     has no page that holds it), except where the band meets upright
   *     tables and its first unit fits neither past them nor below them.
   *   - In band order, each note on the page takes the largest part that
   *     leaves the notes after it their first units.
   *   - Only if that cuts a note does the page print the document's
   *     continuation notice: the band is then planned once more with the
   *     notice's room taken at its end, the first note cut carrying it. A
   *     page that cuts no note reserves nothing for it, and the notice
   *     takes no part in which notes start: the plan with it is kept only
   *     when the same notes are on the page and the band still fits it.
   *   - Every note cut, and every note not on the page, continues on the
   *     next page in band order, where it is carried (1). While a note that
   *     has not started waits there, no later note starts on this page
   *     (footnoteAdmissionForIds): a later reference that can move moves
   *     behind it.
   *
   * Only first units and the parts the page keeps are laid out, never the
   * whole of what is left of a note, and first units only of the notes the
   * page can start and the first one it cannot: a note carried over the
   * pages of a continued table costs work linear in its length, and the
   * notes that wait behind such a table work linear in their number. The
   * carried notes are a queue worked on from its front
   * (pending-note-queue.ts): the notes a page reaches are taken there and
   * what is left of them put back there; the others are not moved.
   *
   * So no line of the band lies outside the page; a note starts on the page
   * of its reference whenever its first unit fits the note area left by the
   * first units before it; notes start in reference order; and a page that
   * cuts a note ends with the notice and is followed by a band that opens
   * with the continuation separator. Library policy: a note whose first
   * unit does not fit starts on the next page, although its reference
   * stays; the band of a start with no upright table it meets lies over
   * the boxes where the first units need the room; and where the notice's
   * room would keep a note from starting or put the band past the page,
   * the page cuts its notes without printing it (as a carried note is kept
   * without it, placePendingFootnoteContinuations).
   *
   * Not decided here: notes that cannot continue (continuation off) are
   * placed whole on the page, below the tables they meet where they do not
   * fit past the boxes; a page-wide note area
   * (compatibility mode 15) admits the notes of the multi-column section
   * that owns it. A one-column page is decided here also in a document
   * whose other sections have such an area, and the notes referred to
   * later on that page join this band (modernFootnoteAdmission).
   */
  const admitPageStartNotes = (
    referenceIds: readonly string[],
    inlineExtentPt: number,
    intact: FootnoteAdmission,
    intactReservePt: number,
    /** The text exclusions of the upright tables this admission places,
     * which the page has not registered yet. */
    candidateExclusions: readonly LayoutRect[] = [],
    /** The page is closing: its body is laid out, and the band takes the
     * room that body left (growPageStartBand). */
    closing = false,
  ): PageStartNoteAdmission => {
    const pageIndex = state.flow.pageIndex;
    const contentEndPt = committedFootnoteContentEndPt();
    // `word-vertical-section-upright-footnote-band`: the upright text
    // exclusions a band laid out from the end of the page's flow can meet,
    // and the inline room every strip of such a band has below them.
    const location = acquisitionLocation(state);
    const flowEndPt = perColumnFootnoteBands() ? state.flow.cursorBlockPt : state.flow.deepestColumnBlockPt;
    const column = Object.freeze({ xPt: location.availableBounds.xPt, widthPt: inlineExtentPt });
    const reaches = (bounds: LayoutRect) => bounds.yPt + bounds.heightPt > flowEndPt
      && bounds.xPt <= column.xPt + column.widthPt && bounds.xPt + bounds.widthPt >= column.xPt;
    const met = [
      ...(session.uprightExclusionsAhead?.(flowEndPt, column.xPt, column.xPt + column.widthPt) ?? []),
      ...candidateExclusions.filter(reaches),
    ];
    const narrowedSpan = met.length > 0
      ? uprightFootnoteBandInlineSpan(met, column, location.section.grid.kind === 'none'
        ? WORD_UPRIGHT_TABLE_LEAST_ROOM_BELOW_NO_GRID_PT : WORD_UPRIGHT_TABLE_LEAST_ROOM_BELOW_PT)
      : null;
    /** Whether every line of `layouts`, of their separator stories and of
     * the cells of their tables, and the box of every other block, lies in
     * `span` along the inline axis: a
     * band below the tables clears them and stays on the page only if
     * nothing of it reaches out of its strips (a line moved by a negative
     * indent, a glyph wider than the strip). Ink is not tested: glyph ink and
     * the border rules of a table in a note straddle their boxes as they do
     * anywhere. */
    const withinSpan = (layouts: readonly NoteLayout[], span: FootnoteInlineSpan): boolean => {
      const inside = (bounds: LayoutRect) => atMostWithinLayoutPrecision(span.xPt, bounds.xPt)
        && atMostWithinLayoutPrecision(bounds.xPt + bounds.widthPt, span.xPt + span.widthPt);
      const paragraphInside = (paragraph: ParagraphLayout | undefined) => !paragraph
        || paragraph.lines.every((line) => inside(line.bounds));
      /** A table of a note story, its cell lines placed as layout projects
       * them (tableCellBlockPlacement), `dx` along the inline axis from the
       * table's own coordinates. A rotated cell is tested by its box. */
      const tableInside = (table: TableLayout, dx: number): boolean => inside({ ...table.flowBounds, xPt: table.flowBounds.xPt + dx })
        && table.rows.every((row) => row.cells.every((cell) => cell.verticalText
          ? inside({ ...cell.flowBounds, xPt: cell.flowBounds.xPt + dx })
          : cell.blocks.every((block) => {
            const offset = dx + tableCellBlockPlacement(cell, block).xPt - block.layout.flowBounds.xPt;
            return block.layout.kind === 'table' ? tableInside(block.layout, offset)
              : block.layout.lines.every((line) => inside({ ...line.bounds, xPt: line.bounds.xPt + offset }));
          })));
      return layouts.every((note) => note.story.blocks.every((block) => block.kind === 'paragraph'
          ? paragraphInside(block) : block.kind === 'table' ? tableInside(block, 0) : inside(block.flowBounds))
        && [note.leading, note.trailing].every((story) => !story || (paragraphInside(story.paragraph)
          && (story.followingParagraphs ?? []).every(paragraphInside))));
    };
    /** The band laid out below the tables, or null where its strips
     * cannot hold it within the page (a note, separator or notice story
     * that exceeds the capacity of its narrowed container). */
    const narrowedOrNull = <T, >(acquire: () => T): T | null => {
      try {
        return acquire();
      } catch (error) {
        if (error instanceof NoteCapacityExceededError || error instanceof FlowCapacityExceededError) return null;
        throw error;
      }
    };
    if (services.allowFootnoteContinuation !== true) {
      // Whole notes that do not fit past the boxes lie below the tables
      // where the page holds them there (library policy: a note that
      // cannot continue stays whole); otherwise they are admitted as
      // without a table to meet.
      if (!footnoteReserveInvadesCommittedPageContent(intactReservePt)) return intact;
      const narrowed = narrowedSpan ? narrowedOrNull(() => footnoteAdmissionForIds(
        referenceIds, inlineExtentPt, undefined, undefined, undefined, narrowedSpan)) : null;
      return narrowed && narrowedSpan && withinSpan(narrowed.layouts, narrowedSpan) && atMostWithinLayoutPrecision(
        narrowed.reservePt, activeBlockEndPt(state) - state.footnoteReservePt - flowEndPt,
      ) ? narrowed : footnoteAdmissionForIds(referenceIds, inlineExtentPt);
    }
    const band = activeFootnoteBandId();
    const record = pageStartBand?.pageIndex === pageIndex && pageStartBand.band === band ? pageStartBand : null;
    // The page holds no note fragment but this band's, and the queue is as
    // this band left it.
    const owned = (footnoteLayoutsByPage.get(pageIndex)?.length ?? 0) === (record?.ownedCount ?? 0)
      && (record !== null || pendingFootnotes.size === 0);
    // The notes carried to the page, as the page found them.
    const open = owned ? record?.open ?? pendingFootnotes.snapshot() : null;
    const carriedCount = open ? PendingNoteQueue.sizeOf(open) : 0;
    // Nothing to cut: the notes fit whole past the boxes, and so does the
    // band this procedure placed before them. A closing page re-plans the
    // band it owns, and nothing else.
    if (closing ? !owned : !footnoteReserveInvadesCommittedPageContent(intactReservePt) && (
      !owned || carriedCount + (record?.referenceIds.length ?? 0) === 0
      || atMostWithinLayoutPrecision(state.footnoteReservePt + intactReservePt, activeBlockEndPt(state) - contentEndPt)
    )) return intact;
    const committed = footnoteIdsByPage.get(pageIndex);
    const newIds = [...new Set(referenceIds)].filter((id) => committed?.has(id) !== true);
    if (newIds.length > 0) {
      if (continuousSectionNotePage === pageIndex) return footnoteAdmissionForIds(newIds, inlineExtentPt);
      // A page-wide note area admits the notes of the multi-column
      // section that owns it, not those of a one-column page.
      const modern = pageNotesOwnedByOneColumn() ? undefined : modernFootnoteAdmission(newIds, false);
      if (modern !== undefined) return modernAdmissionResult(newIds, modern);
    }
    const ids = owned ? [...(record?.referenceIds ?? []), ...newIds] : newIds;
    if (carriedCount === 0 && ids.length === 0) return intact;
    // What the page holds besides this band stays (none when it is `owned`).
    const heldPt = owned ? 0 : state.footnoteReservePt;
    const pageRoomPt = Math.max(0, activeBlockEndPt(state) - heldPt
      - (perColumnFootnoteBands() ? state.flow.cursorBlockPt : state.flow.deepestColumnBlockPt));
    const pastStartPt = Math.max(0, activeBlockEndPt(state) - heldPt - contentEndPt);
    type Cut = (
      capacityPt: number, notice?: ContinuationNoticeProvider, extent?: FootnotePartitionExtent,
    ) => FootnotePartition | null;
    const opensBand = owned || !bandHasFootnotes(band);
    type Item = Readonly<{ id: string; cursor: FootnoteCursor | null; cut: Cut }>;
    // Notes not started wait in the queue ahead of these (a band this
    // procedure does not own): none of these starts before them.
    const waitsBehindQueue = !owned && deferredNoteHeadPending();
    /** The band laid out in `span` (the column's when undefined), in at
     * most `roomPt`: `areaOf` gives its area from the first units the page
     * starts, and `mayDefer` lets the first note wait for the next page too
     * when its first unit does not fit. */
    const planner = (
      span: FootnoteInlineSpan | undefined,
      roomPt: number,
      areaOf: (firstUnitsPt: number) => number,
      mayDefer: boolean,
    ) => {
      // Each note referred to is laid out on its own, at the origin of its
      // story, as a carried one is: the band places the parts by their
      // advances, and a part cut from notes laid out one after another would
      // keep the offset of the whole notes before it.
      const heads: readonly Item[] = ids.flatMap((id, index) => acquireFootnoteHeads(
        [id], inlineExtentPt, opensBand && carriedCount === 0 && index === 0, span,
      )).map((note) => ({
        id: note.source.storyInstance, cursor: null,
        cut: ((capacityPt, notice, extent) => partitionFootnote(note, null, capacityPt, notice, extent)) as Cut,
      }));
      // The band in order: the carried notes, then the notes referred to. A
      // carried note is taken from the queue only when the plan reaches it.
      const itemCount = carriedCount + heads.length;
      const reachedItems: Item[] = [];
      const itemAt = (index: number): Item => {
        const reached = reachedItems[index];
        if (reached) return reached;
        if (index >= carriedCount) return reachedItems[index] = heads[index - carriedCount]!;
        const { id, cursor } = pendingFootnotes.atSnapshot(open!, index)!;
        return reachedItems[index] = {
          id, cursor,
          cut: ((capacityPt, notice, extent) =>
            acquireCarriedNote(id, cursor, capacityPt, opensBand && index === 0, notice, extent, span)) as Cut,
        };
      };
      // The first unit of each note: what a cut of it keeps at least. Only
      // that unit is laid out here, and below only the part the page keeps,
      // never the whole of what is left of a note; and only for the notes the
      // page can start and the first one it cannot, never for the queue of
      // notes that wait behind that one.
      const firstUnitsPt: number[] = [];
      // The notes with no unit to cut at (a story the partitioner divides
      // only once note overflow recovery is granted, such as one with a
      // table): the whole note stands for its first unit.
      const undivided: string[] = [];
      // A note that cannot be laid out here keeps the band as it is.
      let unsized = false;
      const firstUnitPt = (index: number): number => {
        const known = firstUnitsPt[index];
        if (known !== undefined) return known;
        const item = itemAt(index);
        const first = item.cut(Number.MAX_VALUE, undefined, 'minimum');
        const whole = first ?? (item.cursor === null ? item.cut(Number.MAX_VALUE) : null);
        if (!whole || (!first && whole.nextCursor)) {
          unsized = true;
          return firstUnitsPt[index] = Number.POSITIVE_INFINITY;
        }
        if (!first) undivided.push(item.id);
        return firstUnitsPt[index] = whole.fragment.advancePt;
      };
      const plan = (noticeLayout: NoteSeparatorLayout | null) => {
        const noticePt = noticeLayout?.advancePt ?? 0;
        let onPage = 0;
        let onPageFirstUnitsPt = 0;
        for (let index = 0; !waitsBehindQueue && index < itemCount; index += 1) {
          const firstPt = firstUnitPt(index);
          if (unsized || ((onPage > 0 || mayDefer)
            && !atMostWithinLayoutPrecision(onPageFirstUnitsPt + firstPt + noticePt, roomPt))) break;
          onPageFirstUnitsPt += firstPt;
          onPage += 1;
        }
        if (unsized) onPage = 0;
        const areaPt = Math.min(roomPt, areaOf(onPageFirstUnitsPt + noticePt));
        let usedPt = 0;
        let laterFirstUnitsPt = onPageFirstUnitsPt;
        let forced = false;
        let notice: ContinuationNoticeProvider | undefined = noticeLayout ? () => noticeLayout : undefined;
        const partitions = Array.from({ length: onPage }, (_, index): FootnotePartition => {
          const item = itemAt(index);
          const firstPt = firstUnitsPt[index]!;
          laterFirstUnitsPt -= firstPt;
          const capacityPt = Math.max(firstPt, areaPt - noticePt - usedPt - Math.max(0, laterFirstUnitsPt));
          let partition = item.cut(capacityPt, notice, 'largest-with-reserved-notice')
            ?? item.cut(Number.MAX_VALUE, undefined, 'minimum');
          if (!partition) {
            // No unit to cut at and no room for the whole note.
            forced = true;
            partition = item.cut(Number.MAX_VALUE);
          }
          if (!partition) throw new Error('A page-start note lost its first unit');
          // One continuation notice per page band.
          if (partition.fragment.trailing) notice = undefined;
          usedPt += partition.fragment.advancePt - (partition.fragment.trailing?.advancePt ?? 0);
          return partition;
        });
        return {
          partitions, onPage, forced,
          fitsPage: atMostWithinLayoutPrecision(
            partitions.reduce((sum, partition) => sum + partition.fragment.advancePt, 0), roomPt),
          overStart: !atMostWithinLayoutPrecision(areaPt, pastStartPt),
          cutsNote: partitions.some((partition) => partition.nextCursor !== null),
        };
      };
      return { span, heads, itemAt, itemCount, undivided, plan, planned: plan(null), unsized: () => unsized };
    };
    // `word-vertical-section-upright-footnote-band`: where the room past
    // the start's boxes holds the first unit of every note of the band, the
    // band lies there, in its column, and holds as much as fits it. Where
    // it does not, the band lies over the tables' block range and below
    // them in every strip (uprightFootnoteBandInlineSpan): it takes the
    // first units of its notes where they are referred to, and when the
    // page closes the room its body left (growPageStartBand). With less
    // room below the tables than a strip holds text in, the band keeps to
    // the room past the boxes, and the notes whose first units do not fit
    // there start on the next page. Without a table the band can meet, it
    // takes the room past the boxes, or as much more as its first units
    // need. (Measured: bands of one note, and of two notes neither of
    // which fits past the boxes; a band past the boxes holding only some
    // of its first units goes below the tables by extension.)
    const wholeLine = (candidate: ReturnType<typeof planner>) => !candidate.unsized()
      && candidate.planned.onPage === candidate.itemCount && !candidate.planned.cutsNote;
    let chosen: ReturnType<typeof planner>;
    if (met.length === 0) {
      chosen = closing ? planner(undefined, pageRoomPt, () => pageRoomPt, true)
        : planner(undefined, pageRoomPt, (firstUnitsPt) => Math.max(pastStartPt, firstUnitsPt), false);
    } else {
      const past = planner(undefined, pastStartPt, () => pastStartPt, true);
      const tried = !(past.planned.onPage === past.itemCount || past.unsized() || !narrowedSpan);
      const below = tried ? narrowedOrNull(() => planner(narrowedSpan, pageRoomPt,
        (firstUnitsPt) => closing ? pageRoomPt : firstUnitsPt, true)) : null;
      if (!tried) {
        chosen = past;
      } else if (below && !below.unsized() && below.planned.onPage > 0 && below.planned.onPage >= past.planned.onPage
        && withinSpan(below.planned.partitions.map((partition) => partition.fragment), narrowedSpan!)) {
        chosen = below;
      } else {
        // The strips below the tables do not take this band: a first unit
        // they cannot hold within the page (an authored separator or notice
        // that rewraps into more strips than the page has), a line of it
        // that would reach out of them (in a cell of a note's table too), or
        // fewer notes started than the room past the boxes starts. The band
        // is then planned as without a table to meet: past the boxes, or
        // over them as far as its first units need; a closing page keeps
        // the band it has.
        if (closing) return intact;
        chosen = planner(undefined, pageRoomPt, (firstUnitsPt) => Math.max(pastStartPt, firstUnitsPt), false);
      }
    }
    const { heads, itemAt, itemCount, undivided, plan } = chosen;
    let { planned } = chosen;
    if (chosen.unsized()) return intact;
    // A note with no unit to cut at that the page cannot place whole past
    // the start's boxes is divided like any note the page cannot hold: note
    // overflow recovery is asked for it, the page is laid out again, and
    // its first unit is then its first row or line.
    if (planned.forced || planned.overStart || planned.cutsNote || planned.onPage < itemCount) {
      const unrecovered = undivided.filter((id) => !recoveryAllowed('footnote', [id]));
      if (unrecovered.length > 0) {
        throw new NoteOverflowRecoveryRequired('footnote', unrecovered,
          new NoteCapacityExceededError('footnote', pageIndex, band));
      }
    }
    // Only a page that cuts a note prints the continuation notice, and only
    // then does the notice take room: the band is planned again with it.
    if (planned.cutsNote) {
      // A band added to one that already ends with the notice reserves no other.
      const noticeLocation = chosen.span ? Object.freeze({ ...location, availableBounds: Object.freeze({
        ...location.availableBounds, xPt: chosen.span.xPt, widthPt: chosen.span.widthPt }) }) : location;
      const span = chosen.span;
      // Below the tables, a notice whose strips the page cannot hold counts
      // as one that does not fit.
      const noticeLayout = (span ? narrowedOrNull : <T, >(acquire: () => T) => acquire())(
        () => continuationNoticeFor(noticeLocation, span?.widthPt ?? inlineExtentPt, false, owned)?.() ?? null);
      const noticed = noticeLayout ? (span ? narrowedOrNull : <T, >(acquire: () => T) => acquire())(
        () => plan(noticeLayout)) : null;
      // The notice takes no part in which notes start on the page: where
      // its room would keep a note from starting, would put the first unit
      // of the band's first note past the page's edge, or where a line of
      // it would reach out of the strips below the tables, the page keeps
      // the plan made without it and prints no notice.
      if (noticed && noticed.onPage === planned.onPage && noticed.cutsNote
        && (noticed.fitsPage || !planned.fitsPage)
        && (!span || withinSpan(noticed.partitions.map((partition) => partition.fragment), span))) planned = noticed;
    }
    const { partitions, onPage } = planned;
    const carriedOnPage = Math.min(onPage, carriedCount);
    // The notes referred to: the parts the page keeps, and what continues.
    // None of them is on the page while a carried note still waits.
    const layouts: NoteLayout[] = [];
    const continuations: Array<Readonly<{ id: string; cursor: FootnoteCursor | null }>> = [];
    heads.forEach((head, at) => {
      const partition = carriedCount + at < onPage ? partitions[carriedCount + at]! : null;
      if (partition) layouts.push(partition.fragment);
      if (!partition || partition.nextCursor) {
        continuations.push(Object.freeze({ id: head.id, cursor: partition ? partition.nextCursor : null }));
      }
    });
    const bandPt = partitions.reduce((sum, partition) => sum + partition.fragment.advancePt, 0);
    // A closing page only lets its band grow: it keeps the band it has
    // unless the new one holds every note whole or takes more room.
    if (closing && !(wholeLine(chosen) && carriedOnPage === carriedCount)
      && atMostWithinLayoutPrecision(bandPt, state.footnoteReservePt)) return intact;
    return Object.freeze({
      ids: Object.freeze(ids),
      layouts: Object.freeze(layouts),
      continuations: Object.freeze(continuations),
      reservePt: bandPt - (owned ? state.footnoteReservePt : 0),
      band: Object.freeze({
        owned,
        open,
        carried: Object.freeze(partitions.slice(0, carriedOnPage).map((partition, index) =>
          Object.freeze({ id: itemAt(index).id, partition }))),
        referenceIds: Object.freeze(ids),
      }),
    });
  };
  // `word-vertical-section-upright-footnote-band`: a page whose start is a
  // run of upright tables gave their notes no more than their first units
  // where they were referred to; once its body is laid out and before it
  // closes, the band takes the room that body left (admitPageStartNotes),
  // so the notes it cut continue only as far as the page cannot hold them.
  growPageStartBand = () => {
    if (pendingFootnotes.size === 0 || services.allowFootnoteContinuation !== true) return;
    const pageIndex = state.flow.pageIndex;
    if (pageStartRun?.pageIndex !== pageIndex || pageStartBand?.pageIndex !== pageIndex
      || pageStartBand.band !== activeFootnoteBandId()
      || activeRegion(state).writingMode === 'horizontal-tb') return;
    const notes = admitPageStartNotes([], acquisitionLocation(state).availableBounds.widthPt, NO_FOOTNOTE_ADMISSION, 0,
      undefined, true);
    if (notes.band) commitPageStartNotes(notes);
  };
  /** Commits the notes admitPageStartNotes admitted for a fragment of the
   * page's start, once the fragment is placed. */
  const commitPageStartNotes = (notes: PageStartNoteAdmission) => {
    const pageIndex = state.flow.pageIndex;
    const band = activeFootnoteBandId();
    const record = pageStartBand?.pageIndex === pageIndex && pageStartBand.band === band ? pageStartBand : null;
    const owned = notes.band?.owned
      ?? ((footnoteLayoutsByPage.get(pageIndex)?.length ?? 0) === (record?.ownedCount ?? 0)
        && (record !== null || pendingFootnotes.size === 0));
    const open = notes.band?.open ?? record?.open ?? pendingFootnotes.snapshot();
    if (notes.band?.owned) {
      // The band is laid out anew: the page gives up the fragments it holds
      // and the queue is again as the page found it.
      const pageIds = footnoteIdsByPage.get(pageIndex);
      const bandIds = footnoteIdsByBand.get(band);
      for (const id of record?.openedIds ?? []) { pageIds?.delete(id); bandIds?.delete(id); }
      footnoteLayoutsByPage.delete(pageIndex);
      footnoteHostShiftsByPage.delete(pageIndex);
      footnoteReserveByPage.delete(pageIndex);
      footnoteReserveByBand.delete(band);
      columnBandReservesByPage.get(pageIndex)?.delete(band);
      incomingTailPages.delete(pageIndex);
      pendingFootnotes.restore(open);
      state = setBodyFootnoteReserve(state, 0);
      // The carried notes on the page leave the front of the queue; what is
      // left of them goes back there, ahead of the notes that still wait.
      const left: Array<Readonly<{ id: string; cursor: FootnoteCursor | null }>> = [];
      for (const { id, partition } of notes.band.carried) {
        commitCarriedNote(id, partition);
        if (partition.nextCursor) left.push(Object.freeze({ id, cursor: partition.nextCursor }));
      }
      pendingFootnotes.replacePrefix(notes.band.carried.length, left);
    }
    commitFootnotes(notes.ids, notes.layouts, notes.continuations);
    pageStartBand = Object.freeze({
      pageIndex,
      band,
      open,
      openedIds: notes.band?.owned ? Object.freeze(notes.band.carried.map((tail) => tail.id)) : record?.openedIds ?? Object.freeze([]),
      referenceIds: owned
        ? notes.band?.referenceIds ?? Object.freeze([...(record?.referenceIds ?? []), ...notes.ids])
        : Object.freeze([]),
      // A page that holds other fragments never matches this count.
      ownedCount: owned ? footnoteLayoutsByPage.get(pageIndex)?.length ?? 0 : -1,
    });
  };
  // A region is "fresh" only when moving on cannot gain space. A page whose
  // note band already holds committed lines (carried tails of earlier notes,
  // placed before any body) is not: those lines belong to their own notes and
  // shrink page by page, so relocating gains their space and the next page
  // can still progress. Treating such a page as fresh would force a block in
  // with a note it cannot hold, pushing the page-bottom band (§17.11.21) off
  // the page. Continuation-off pages carry no tails, so there this is the
  // existing body-content rule.
  // Once a page keeps a reference unit that admission rejected (hold), the
  // same fresh page cannot gain capacity by moving that reference group again.
  // Incoming tails still own their band and may require reference relocation.
  const pageCanGainSpaceByRelocating = (): boolean => (
    state.flow.pageHasContent || (state.footnoteReservePt > 0
      && !(noteController?.hasForcedHeads && incomingTailSourceIds.size === 0))
  );
  /** Whether a page may end within a paragraph of so many lines. */
  const canBeCut = (paragraph: BodyParagraphSourceInput, lineCount: number): boolean =>
    !paragraph.keepLines && lineCount >= (paragraph.widowControl ? 4 : 2);
  /** WORD_KEEP_NEXT_BEFORE_TABLE: the column of the page holds nothing above
   * the entry but the paragraphs kept with it: the page starts with them. */
  const startsColumnWithKept = (entryIndex: number): boolean => {
    if (state.flow.regionStartBlockPt > state.flow.pageContentStartBlockPt + 1e-6) return false;
    const { flowDomainId } = acquisitionLocation(state);
    let at = entryIndex - 1;
    let last = allocations.length - 1;
    for (; allocations[last]?.flowDomainId === flowDomainId; last -= 1, at -= 1) {
      while (input.sequence[at]?.kind === 'consume-source') at -= 1;
      const entry = input.sequence[at];
      if (entry?.kind !== 'body-block' || entry.block.kind !== 'paragraph' || !entry.block.keepNext) return false;
    }
    return true;
  };
  const noteContinuationEligibilityByEntry = new Map<number, boolean>();
  const noteContinuationBeforeHardBreak = (entryIndex: number): boolean => {
    const cached = noteContinuationEligibilityByEntry.get(entryIndex);
    if (cached !== undefined) return cached;
    // word-paragraph-footnote-continuation: cache traversed entries so the
    // bounded compatibility lookahead visits each following block once.
    const visited = [entryIndex];
    const finish = (eligible: boolean): boolean => {
      visited.forEach((index) => noteContinuationEligibilityByEntry.set(index, eligible));
      return eligible;
    };
    for (let index = entryIndex + 1; index < input.sequence.length; index += 1) {
      const prior = noteContinuationEligibilityByEntry.get(index);
      if (prior !== undefined) return finish(prior);
      const next = input.sequence[index]!;
      if (wordFootnoteLookaheadBoundary(next)) return finish(true);
      const block = next.kind === 'body-block' ? next.block
        : next.kind === 'adjacent-table-group' ? next : null;

      if (block) {
        const location = acquisitionLocation(state);
        const measurement = session.measureFollowingBlock({
          input: block,
          location,
          availableInlineExtentPt: location.availableBounds.widthPt,
        });
        if ((measurement.fullFootnoteReferenceIds?.length ?? 0) > 0) return finish(false);
      }
      visited.push(index);
    }
    return finish(false);
  };
  /**
   * Reference-line footnote plans for one paragraph placement attempt
   * (word-reference-line-footnote-allocation; continuation mode only).
   *
   * Events and immutability: each line that first references notes not yet
   * on the page is one admission event. Its plan is acquired once and is
   * immutable: a later event can only add reserve. The reserve charged for a
   * candidate ending at line `e` is the sum of the plans of events at or
   * before `e`, so it never decreases as the candidate grows. If an event's
   * plan cannot fit (no real line of its last note, or its preceding new
   * notes cannot stay whole), the plan is charged whole, the candidate
   * through that line fails, and that line is rejected together with every
   * later line; earlier plans, their source cursors and their charge are
   * untouched and are exactly what `admissionThrough` commits.
   *
   * Body admission unit: a plan is sized against the smallest body fragment
   * the paragraph's own line constraints let end at or after its reference
   * line, not against the reference line alone — all remaining lines for
   * keepLines at its start or after a covered-page drain (§17.3.1.14),
   * else the first end that leaves neither an orphan nor a widow (§17.3.1.44).
   * A note head therefore never consumes body space those constraints
   * require. Where the page already has content, that strict unit governs
   * and the selector relocates the paragraph if it does not fit. On a fresh
   * region relocation cannot help, so a unit that cannot fit (the
   * constraint is impossible there) yields to the next weaker unit, ending
   * with the reference line itself; content still progresses.
   *
   * Work frontier: prefix charges come from one exact prefix-advance index
   * (no slice per event), pending ids/notice ownership and cumulative
   * reserves are maintained incrementally, and text-after facts are
   * precomputed. Where the reserve is a monotone prefix sum (horizontal,
   * splittable, no keepLines unit), planning stops at the first event whose
   * own candidate is proven inadmissible (body through its line plus the
   * cumulative reserve exceeds the selector's limit, or the band would
   * invade a committed column) and at an anchor-deferral line limit. Every
   * longer candidate then fails too: its body and reserve can only be
   * larger, and a completed fragment's admission extent is at least that
   * prefix's advance because horizontal admission only discounts authored
   * trailing space. The truncated sum returned for such candidates is a
   * sound lower bound; no plan beyond the frontier is acquired or charged
   * to the footnote work budget.
   */
  type ReferenceLineFootnotePlans = Readonly<{
    reservePt(lineEnd: number): number;
    admissionThrough(lineEnd: number): FootnoteAdmission;
    /** The lines of a keepLines paragraph go to the next page together: a
     * later note of theirs has no place here. */
    readonly movesKeptLines: boolean;
  }>;
  const referenceLineFootnotePlans = (
    layout: ParagraphLayout,
    options: Readonly<{
      indivisible: boolean;
      continuesFromPrevious: boolean;
      entryIndex: number;
      /** Whether moving the paragraph on can gain space (the selector's own
       * relocation flag); false only for a genuinely fresh region. */
      canRelocate: boolean;
      /** keepLines that still governs this fragment. */
      keepLines: boolean;
      widowControl: boolean;
      lineEndLimit: number | undefined;
      /** The selector's block limit, including any trailing-mark allowance. */
      admissionLimitPt: number;
      /** Authored §17.3.1.33 space after, as given to the selector. */
      authoredSpaceAfterPt: number;
      writingMode: WritingMode;
    }>,
  ): ReferenceLineFootnotePlans => {
    const location = acquisitionLocation(state);
    const inlineExtentPt = location.availableBounds.widthPt;
    const availablePt = location.availableBounds.heightPt;
    const freshExtentPt = freshNotePageExtent(state);
    const canRelocate = options.canRelocate;
    // Carried-tail class: this page's band already opens with real retained
    // lines of an earlier note (committed before any body). A page fact,
    // independent of capacity, so the real plans and the mandatory-unit minima
    // read the same value. Heads are still sized from `availablePt`, which
    // already excludes that committed tail reserve exactly once.
    const pageOpensWithIncomingTail = incomingTailPages.has(state.flow.pageIndex);
    const total = layout.lines.length;
    const frontierBounded = !options.indivisible && !options.keepLines
      && options.writingMode !== 'vertical-rl';
    const prefixAdvancesPt = options.indivisible
      ? null
      : paragraphContinuingPrefixAdvancesPt(layout, options.continuesFromPrevious);
    // A unit that completes the paragraph is charged with its retained advance,
    // including authored spacing after: §17.3.1.33 spacing follows the last
    // line, and here the note band (§17.11) follows the body, so the body ends
    // at the band rather than at a page edge. The selector's page/column-edge
    // trailing-space admission (WORD_TRAILING_SPACE_AFTER_FIT_ADMISSION) does
    // not hold at that boundary (WORD_SPACE_AFTER_ABOVE_FOOTNOTES), so plans
    // do not use it. Public Word 16.113.3
    // controls with exact lines split the note at the same point.
    const bodyAdvancePt = (lineEnd: number): number => prefixAdvancesPt === null
      ? layout.advancePt
      : lineEnd < total ? prefixAdvancesPt[lineEnd]! : prefixAdvancesPt[total]! + layout.spacing.afterPt;
    // The completing body without only its admissible authored after, through
    // the selector's own trailing-space projection. It never sizes a head; it
    // only identifies the after-only class for wordParagraphFootnoteMayContinue.
    const completingBodyWithoutAfterPt = wordFinalParagraphAdmissionExtentPt({
      advancePt: bodyAdvancePt(total),
      retainedSpaceAfterPt: layout.spacing.afterPt,
      authoredSpaceAfterPt: options.authoredSpaceAfterPt,
    });
    // Text after an event's first reference, without suffix copies: a
    // custom-mark reference is a zero-width anchor host and is still the
    // event's reference (§17.18.34 ownership), not following text.
    const isFollowingText = (placement: ParagraphLayout['lines'][number]['placements'][number]) =>
      placement.kind === 'text' && placement.noteReference?.kind !== 'footnote'
      && placement.text.trim().length > 0;
    const textFromLine = new Array<boolean>(total + 1).fill(false);
    for (let line = total - 1; line >= 0; line -= 1) {
      textFromLine[line] = textFromLine[line + 1]! || layout.lines[line]!.placements.some(isFollowingText);
    }
    const textAfterReference = (line: number, ids: ReadonlySet<string>): boolean => {
      const placements = layout.lines[line]?.placements ?? [];
      const first = placements.findIndex((placement) =>
        (placement.kind === 'text' || placement.kind === 'anchor-host')
        && placement.noteReference?.kind === 'footnote' && ids.has(placement.noteReference.id));
      if (first < 0) return false;
      return placements.slice(first + 1).some(isFollowingText) || textFromLine[line + 1]!;
    };
    type FootnoteEvent = Readonly<{ referenceLine: number; lineEnd: number; ids: readonly string[] }>;
    const events: FootnoteEvent[] = [];
    const seen = new Set<string>();
    layout.lines.forEach((line, index) => {
      const ids = footnoteIdsInRetainedLines([line]).filter((id) => !seen.has(id));
      ids.forEach((id) => seen.add(id));
      if (ids.length === 0) return;
      if (options.indivisible && events.length > 0) {
        // An indivisible fragment is admitted whole: one event at its end.
        const merged = events.pop()!;
        events.push({ ...merged, ids: [...merged.ids, ...ids] });
      } else {
        events.push({ referenceLine: index, lineEnd: options.indivisible ? total : index + 1, ids });
      }
    });
    const eventsThrough = new Array<number>(total + 1).fill(0);
    for (const event of events) eventsThrough[event.lineEnd] = (eventsThrough[event.lineEnd] ?? 0) + 1;
    for (let lineEnd = 1; lineEnd <= total; lineEnd += 1) eventsThrough[lineEnd]! += eventsThrough[lineEnd - 1]!;
    const admissionUnitEnds = (lineEnd: number): readonly number[] => {
      if (options.indivisible) return [total];
      const ends: number[] = [];
      if (options.keepLines) ends.push(total);
      if (options.widowControl) ends.push(widowLegalLineEnd(lineEnd, total));
      ends.push(lineEnd);
      return [...new Set(ends)];
    };
    const plans: FootnoteAdmission[] = [];
    const cumulativePt = [0];
    const pending = { ids: new Set<string>(), carriesNotice: false, joinsUnit: false };
    let frontierReached = false;
    // Notes are printed in the order of their references
    // (WORD_FOOTNOTES_OF_LINE_WAIT). Behind a note that is cut or waits, a
    // later one waits too where the body keeps both lines on this page
    // (`unitThrough`); any other later reference line leaves the page.
    let unitThrough = 0;
    let notesWait = false;
    let movesKeptLines = false;
    const planNext = (): void => {
      const event = events[plans.length]!;
      if (frontierBounded && options.lineEndLimit !== undefined && event.lineEnd > options.lineEndLimit) {
        frontierReached = true;
        return;
      }
      const plannedPt = cumulativePt[plans.length]!;
      pending.joinsUnit = event.lineEnd <= unitThrough;
      const whole = footnoteAdmissionForIds(event.ids, inlineExtentPt, undefined, pending);
      const textAfter = textAfterReference(event.referenceLine, new Set(event.ids));
      const laterEvent = plans.length + 1 < events.length;
      const mayWait = pending.joinsUnit && !noteController && (!canRelocate || compat.footnotesOfLineWait);
      let chosen: FootnoteAdmission | undefined;
      if (notesWait && whole.ids.length > 0) {
        chosen = mayWait ? deferredFootnotes(whole.ids) : modernAdmissionResult(whole.ids, false);
        movesKeptLines ||= !mayWait && options.keepLines && canRelocate
          && atMostWithinLayoutPrecision(bodyAdvancePt(total), freshExtentPt);
      } else for (const unitEnd of admissionUnitEnds(event.lineEnd)) {
        const bodyPt = bodyAdvancePt(unitEnd);
        const wholeChargePt = bodyPt + plannedPt + whole.reservePt;
        const wholeNoteFitsWithReference = atMostWithinLayoutPrecision(wholeChargePt, availablePt)
          && !footnoteReserveInvadesCommittedPageContent(plannedPt + whole.reservePt);
        const wholeNoteFitsFreshPage = atMostWithinLayoutPrecision(wholeChargePt, freshExtentPt);
        // After-only class: a unit that completes the paragraph misses only
        // because of its admissible authored after. The selector would admit
        // that whole note with the after overlapping the band; permitting a
        // split lets a head of at least one real line be sized beside the full
        // charged body below, keeping that after clear of the band.
        // When no real line fits there (a one-line note, or after filling the
        // capacity), the partition is null and the whole note is offered; the
        // selector then moves the reference line with it
        // (WORD_SPACE_AFTER_ABOVE_FOOTNOTES, one column).
        const wholeNoteFitsOnlyWithoutTrailingAfter = !wholeNoteFitsWithReference
          && unitEnd === total
          && unitEnd <= (options.lineEndLimit ?? total)
          && completingBodyWithoutAfterPt < bodyPt
          && atMostWithinLayoutPrecision(
            completingBodyWithoutAfterPt + plannedPt + whole.reservePt, availablePt)
          && !footnoteReserveInvadesCommittedPageContent(plannedPt + whole.reservePt);
        const mayPartition = wordParagraphFootnoteMayContinue({
          wholeNoteFitsWithReference,
          wholeNoteFitsFreshPage,
          textAfterReference: textAfter,
          hardBreakBeforeNextNote: !wholeNoteFitsWithReference && wholeNoteFitsFreshPage
            && !textAfter && !laterEvent && noteContinuationBeforeHardBreak(options.entryIndex),
          wholeNoteFitsOnlyWithoutTrailingAfter,
          pageOpensWithIncomingTail,
          columnBand: perColumnFootnoteBands(),
        });
        chosen = mayPartition
          ? admitFootnotesInOrder(event.ids, inlineExtentPt, Math.max(0, Math.min(
              availablePt - bodyPt,
              additionalFootnoteReserveCapacityPt(),
            ) - plannedPt), pending)
          : whole;
        const unitReservePt = plannedPt + chosen.reservePt;
        const unitFits = unitEnd <= (options.lineEndLimit ?? total)
          && atMostWithinLayoutPrecision(bodyPt + unitReservePt, availablePt)
          && !footnoteReserveInvadesCommittedPageContent(unitReservePt);
        if (canRelocate || unitFits) {
          unitThrough = Math.max(unitThrough, unitEnd);
          // A note that fits does not hold a paragraph of keepLines here
          // for a later one that cannot start; a note that is cut does. Nor
          // does a note wait where only the space after lacks room.
          if (!unitFits && mayWait && !(canRelocate && (options.keepLines || (unitEnd === total
            && atMostWithinLayoutPrecision(bodyPt - layout.spacing.afterPt + unitReservePt, availablePt))))) {
            chosen = deferredFootnotes(whole.ids);
          }
          break;
        }
      }
      plans.push(chosen!);
      // A rejected reference already rules out every longer prefix. Two
      // such markers in a keepLines trial must not sum to Infinity.
      cumulativePt.push(plannedPt === Number.MAX_VALUE ? plannedPt : plannedPt + chosen!.reservePt);
      for (const id of chosen!.ids) pending.ids.add(id);
      if (chosen!.layouts.some((note) => note.trailing)) pending.carriesNotice = true;
      if (chosen!.continuations.length > 0) notesWait = true;
      const cumulative = cumulativePt[plans.length]!;
      if (frontierBounded && event.lineEnd < total && (
        bodyAdvancePt(event.lineEnd) + cumulative > options.admissionLimitPt
        || footnoteReserveInvadesCommittedPageContent(cumulative)
      )) frontierReached = true;
    };
    const planEvents = (count: number): void => {
      while (plans.length < count && !frontierReached) planNext();
    };
    return Object.freeze({
      reservePt: (lineEnd: number) => {
        const count = eventsThrough[Math.min(lineEnd, total)]!;
        planEvents(count);
        return cumulativePt[Math.min(count, plans.length)]!;
      },
      get movesKeptLines() { return movesKeptLines; },
      admissionThrough: (lineEnd: number): FootnoteAdmission => {
        const count = eventsThrough[Math.min(lineEnd, total)]!;
        planEvents(count);
        if (plans.length < count) throw new Error('Footnote plan requested beyond its proven rejection frontier');
        const admitted = plans.slice(0, count);
        return Object.freeze({
          ids: Object.freeze(admitted.flatMap((admission) => admission.ids)),
          layouts: Object.freeze(admitted.flatMap((admission) => admission.layouts)),
          reservePt: cumulativePt[count]!,
          continuations: Object.freeze(admitted.flatMap((admission) => admission.continuations)),
        });
      },
    });
  };
  // `cutSpaceAfterPt`: what a region bottom cut from its space after.
  let previousParagraph: BodyParagraphSourceInput & Readonly<{ cutSpaceAfterPt?: number }> | null = null;
  let currentEntryResume: () => PageEntryResume = () => ({ kind: 'entry', entryIndex: 0 });
  let resumeEntry: PageEntryResume | undefined;
  let restartEntryIndex = 0;
  // WORD_PAGE_BREAK_LINE_OCCUPANCY: the split-mark entry the last break line
  // replaced (the mark is then not laid out), or -1. A break that applies its
  // line commits its transition at the mark, so the destination page's
  // checkpoint holds this decision for a replay that starts there.
  let skippedSplitMarkEntryIndex = -1;
  let pageAcceptances: string[] = [];
  let restorePageCheckpoint: () => PageEntryResume = () => { throw new Error('Missing page note checkpoint'); };
  let installModernNoteArea = () => {};
  const acceptPageNode = (...args: Parameters<typeof acceptNode>): BodyPaginationState => {
    if (canRecoverOnPage) pageAcceptances.push(bodyOccurrenceKey(args[2], acquisitionLocation(args[0]).flowDomainId, args[4]));
    noteProgress.chargePageSequenceCopy(args[0].pages.length);
    const accepted = acceptNode(...args);
    noteProgress.retain(args[1]);
    return accepted;
  };
  /** What takes the live page back to this point of its layout. The page must
   * hold no notes here, as at its start: none are saved. */
  const captureLivePage = (resume: PageEntryResume): (() => PageEntryResume) => {
    const savedState = state;
    const savedPrevious = previousParagraph;
    const savedPendingFrame = pendingFrameRun;
    const savedAutomatic = automaticPageStartEntryIndex;
    const savedHard = standaloneHardPageStartEntryIndex;
    const savedSkippedSplitMark = skippedSplitMarkEntryIndex;
    const savedAutomaticColumn = automaticColumnStart;
    const savedContinuousNotePage = continuousSectionNotePage;
    const savedStartBand = pageStartBand;
    const savedOneColumnStart = oneColumnStartPage;
    const acceptanceCount = pageAcceptances.length;
    const allocationCount = allocations.length;
    const anchorCount = anchorInputs.length;
    const frameCount = frameObservations.length;
    const frameAnchorCount = frameAnchorObservations.length;
    const savedPendingNotes = pendingFootnotes.snapshot();
    const savedAnchorPage = registeredAnchorPage;
    const savedAnchorKeys = [...registeredAnchorKeys];
    const savedDeferralPage = deferralPage;
    const savedDeferralKeys = [...appliedDeferralKeys];
    return () => {
      pageAcceptances.splice(acceptanceCount).forEach(id => acceptedOccurrenceIds.delete(id));
      noteProgress.resetPage();
      allocations.length = allocationCount;
      anchorInputs.length = anchorCount;
      serializedAnchorInputs.length = anchorCount;
      frameObservations.length = frameCount;
      frameAnchorObservations.length = frameAnchorCount;
      const page = savedState.flow.pageIndex;
      // The observer drops every read of the page: those made before this
      // point are reported to it again.
      observer?.onPageAnchorRollback?.(page);
      observedAnchorInputs = Math.min(observedAnchorInputs, anchorCount);
      while (observedAnchorInputs > 0 && anchorInputs[observedAnchorInputs - 1]!.pageIndex >= page) observedAnchorInputs -= 1;
      if (!pageLocalNotes) flushAnchorInputs();
      footnoteIdsByPage.delete(page); footnoteReserveByPage.delete(page);
      footnoteLayoutsByPage.delete(page); footnoteHostShiftsByPage.delete(page);
      columnBandReservesByPage.delete(page); incomingTailPages.delete(page);
      pageBandKeys.forEach(band => { footnoteIdsByBand.delete(band); footnoteReserveByBand.delete(band); });
      pageBandKeys.clear();
      pendingFootnotes.restore(savedPendingNotes);
      pageStartBand = savedStartBand;
      oneColumnStartPage = savedOneColumnStart;
      previousParagraph = savedPrevious;
      pendingFrameRun = savedPendingFrame;
      automaticPageStartEntryIndex = savedAutomatic;
      standaloneHardPageStartEntryIndex = savedHard;
      skippedSplitMarkEntryIndex = savedSkippedSplitMark;
      automaticColumnStart = savedAutomaticColumn;
      continuousSectionNotePage = savedContinuousNotePage;
      registeredAnchorPage = savedAnchorPage; registeredAnchorKeys.clear();
      savedAnchorKeys.forEach(key => registeredAnchorKeys.add(key));
      deferralPage = savedDeferralPage; appliedDeferralKeys.clear();
      savedDeferralKeys.forEach(key => appliedDeferralKeys.add(key));
      state = setBodyBalanceTarget(savedState, balanceTargetFor(savedState));
      return resume;
    };
  };
  capturePageCheckpoint = (nextEntryIndex) => {
    if (!canRecoverOnPage) return;
    const current = currentEntryResume();
    pageAcceptances = [];
    pageBandKeys = new Set();
    // Registries below own only their active page; the following prescan
    // reconstructs them through the canonical acquisition session.
    registeredAnchorPage = -1; registeredAnchorKeys.clear();
    deferralPage = -1; appliedDeferralKeys.clear();
    // A table that ended on the page before resumes at the entry after it.
    restorePageCheckpoint = captureLivePage(current.entryIndex >= nextEntryIndex ? current
      : { kind: 'entry', entryIndex: nextEntryIndex });
  };
  const lastTextTableEntry = !compat.textTableMovesEarlierLines ? -1
    : input.sequence.reduce((last, entry, index) => (
      (entry.kind === 'adjacent-table-group' ? entry.tables.some((table) => table.textAnchoredFloatingTable)
        : entry.kind === 'body-block' && entry.block.kind === 'table' && entry.block.textAnchoredFloatingTable)
        ? index : last), -1);
  // WORD_KEEP_NEXT_SPLIT: whether a kept paragraph is cut is decided once,
  // where the flow reaches it, by the admission, floats and notes it meets
  // there. The paragraphs kept above it stay in expectation of that cut.
  // Where the column ends before the paragraph has a line in it, none of
  // them is cut, and the page is laid out again with these paragraphs moving
  // on as a whole. Each does so at most once per column.
  let awaitedCut: Readonly<{ flowDomainId: string; keptAbove: readonly string[]; cutEntryIndex: number }> | null = null;
  const movesWholeWithNext = new Set<string>();
  const keptRunKey = (entryIndex: number): string => `${acquisitionLocation(state).flowDomainId}\u0000${entryIndex}`;
  const awaitCut = (entryIndex: number, cutEntryIndex: number): void => {
    const { flowDomainId } = acquisitionLocation(state);
    awaitedCut = Object.freeze({
      flowDomainId, cutEntryIndex,
      keptAbove: [...(awaitedCut?.flowDomainId === flowDomainId ? awaitedCut.keptAbove : []), keptRunKey(entryIndex)],
    });
  };
  // WORD_DROP_CAP_MOVES_WITH_PARAGRAPH: the run of consecutive caps placed
  // last, by the entry of its first cap, and the runs that leave a column, by
  // that entry and the column. This ends: a run never leaves from the top of a
  // column, which is where one that leaves arrives, and a run that is to leave
  // a column is not placed in it, so each replay is for a new pair of the two.
  let placedDropCaps: Readonly<{ firstEntryIndex: number; column: string; startsColumn: boolean }> | null = null;
  const dropCapsLeaving = new Set<string>();
  /** The entry of the first of the consecutive drop caps right before
   * `entryIndex`, or `entryIndex` where there is none. */
  const dropCapRunStart = (entryIndex: number): number => {
    let first = entryIndex;
    for (let at = entryIndex - 1; at >= 0; at -= 1) {
      const entry = input.sequence[at]!;
      if (entry.kind === 'body-block' && entry.block.kind === 'paragraph' && entry.block.framed === 'drop-cap') first = at;
      else if (entry.kind !== 'consume-source') break;
    }
    return first;
  };
  /** Before the paragraph, or a further cap, leaves a column that has no part
   * of it: lays the page out again with the caps before it leaving too. */
  const takeDropCapsAlong = (entryIndex: number): void => {
    if (!compat.dropCapMovesWithParagraph || !canRecoverOnPage || !placedDropCaps || placedDropCaps.startsColumn) return;
    const { firstEntryIndex, column } = placedDropCaps;
    if (firstEntryIndex === entryIndex || firstEntryIndex !== dropCapRunStart(entryIndex)
      || column !== acquisitionLocation(state).flowDomainId) return;
    dropCapsLeaving.add(keptRunKey(firstEntryIndex));
    throw new PinnedTablePageReplay();
  };
  settleAwaitedCutBeforeColumnClose = () => {
    if (awaitedCut?.flowDomainId !== acquisitionLocation(state).flowDomainId) return;
    awaitedCut.keptAbove.forEach((key) => movesWholeWithNext.add(key));
    awaitedCut = null;
    throw new PinnedTablePageReplay();
  };
  /** Takes the mark before `block` on a page that holds nothing but body
   * text and floats. */
  const markFlow = (entryIndex: number, block: BodyParagraphSourceInput): void => {
    const pageIndex = state.flow.pageIndex;
    if (entryIndex >= lastTextTableEntry || !canRecoverOnPage || !session.capturePageAcquisition
      || state.footnoteReservePt > 0 || noteController || pendingFootnotes.size > 0 || hasFootnoteReferenceOnPage(pageIndex)
      || uprightPins.size > 0 || uprightDrawingPins.size > 0 || foundDrawingPins.size > 0
      || activeRegion(state).writingMode !== 'horizontal-tb') return;
    const { marks, pins, reached } = textTablesOf(pageIndex);
    const { flowDomainId } = acquisitionLocation(state);
    const registered = new Set(pins.keys());
    const savedReached = [...reached];
    const savedPageTables = [...pageTables.reached];
    const restoreFlow = captureLivePage({ kind: 'entry', entryIndex });
    const restoreAcquisition = session.capturePageAcquisition();
    const index = marks.length;
    marks.push(Object.freeze({
      sourceIndex: block.source.path[0]!,
      keepNext: block.keepNext === true,
      restore: () => {
        const resume = restoreFlow();
        restoreAcquisition();
        marks.length = index;
        reached.clear();
        savedReached.forEach((key) => reached.add(key));
        pageTables.reached.clear();
        savedPageTables.forEach((key) => pageTables.reached.add(key));
        const location = acquisitionLocation(state);
        session.moveAcquisitionCursor(location);
        const added = [...pins].filter(([key, pin]) => pin.flowDomainId === flowDomainId && !registered.has(key));
        if (added.length > 0) registerPageStartAnchors(location, Object.freeze(added.map(([, pin]) => pin.anchor)));
        return resume;
      },
    }));
  };
  installModernNoteArea = () => {
    if (!noteController) return;
    const area = noteController.area;
    const pageIndex = state.flow.pageIndex;
    const layouts = area.chunks.map(chunk => Object.freeze({ ...chunk.layout,
      pageArea: Object.freeze({ heightPt: area.heightPt, offsetPt: chunk.offsetPt }),
    }));
    footnoteLayoutsByPage.set(pageIndex, layouts);
    const actual = new Set(noteController.resetActual());
    footnoteIdsByPage.set(pageIndex, actual);
    liveNoteLayoutsById = new Map();
    for (const note of layouts) {
      const id = note.source.storyInstance;
      const group = liveNoteLayoutsById.get(id) ?? [];
      group.push(note);
      liveNoteLayoutsById.set(id, group);
      noteProgress.authorize(notePolicy?.failure('footnote', [note.source.storyInstance]));
      // A speculative head is not committed until its body reference is.
      if (actual.has(note.source.storyInstance)) noteProgress.retainNote(note);
    }
    footnoteReserveByPage.set(pageIndex, area.heightPt);
    retainBandReserve(pageFootnoteBandId(pageIndex), area.heightPt);
    state = setBodyFootnoteReserve(state, area.heightPt);
    const shifts = new Map<string, number>();
    area.chunks.forEach(chunk => {
      if (chunk.hostShiftPt !== 0) shifts.set(noteBandKey(chunk.layout.flowDomainId,
        chunk.layout.source.storyInstance), chunk.hostShiftPt);
    });
    if (shifts.size > 0) footnoteHostShiftsByPage.set(pageIndex, shifts);
    // The plan saw only the queue's first `modernIncomingCount` notes
    // (openModernIncomingNotes); what is left of them goes back to the front,
    // the notes behind them stay, and the parts of notes this page refers to
    // that continue queue behind every other. The page checkpoint restores
    // the queue before each replay installs its plan again.
    const left: Array<Readonly<{ id: string; cursor: FootnoteCursor | null }>> = [];
    const continued: Array<Readonly<{ id: string; cursor: FootnoteCursor | null }>> = [];
    for (const source of area.remaining) {
      if (incomingTailSourceIds.has(source.id)) {
        // A note carried to the page that had not started (its reference
        // lies on an earlier page, admitPageStartNotes) may wait again.
        left.push(Object.freeze({ id: source.id, cursor: source.cursor ?? null }));
        continue;
      }
      continued.push(Object.freeze({ id: source.id, cursor: source.cursor }));
    }
    pendingFootnotes.replacePrefix(modernIncomingCount, left);
    continued.forEach(note => pendingFootnotes.push(note));
    if (area.chunks.some(chunk => incomingTailSourceIds.has(chunk.layout.source.storyInstance)
      && chunk.layout.story.blocks.some(block => block.kind === 'paragraph' && block.lines.length > 0))) {
      incomingTailPages.add(pageIndex);
    }
  };
  let incomingTailSourceIds = new Set<string>();
  let modernIncomingCount = 0;
  const createModernController = (sources: readonly PageNoteSource[],
    behind?: ConstructorParameters<typeof PageNoteController>[6]) => {
    const location = mode15NoteOwner ?? acquisitionLocation(state);
    const pageIndex = state.flow.pageIndex;
    const section = location.section;
    const ownerRegion = state.pages.at(-1)!.accumulator.sectionRegions.find(region =>
      region.section === section) ?? activeRegion(state);
    const columns = ownerRegion.columnFlowDirection === 'rtl' ? [...section.columns].reverse() : section.columns;
    const maximumPt = state.flow.pageContentEndBlockPt - state.flow.pageContentStartBlockPt;
    const band = `${pageFootnoteBandId(pageIndex)}:band:${ownerRegion.id}:area`;
    const continuingPage = sources[0]?.cursor != null;
    const build = (queue: readonly PageNoteSource[], capacityPt: number, balanced: boolean): PageNoteFlow => {
      const recovery = behind?.recovery === true || recoveryAllowed('footnote', queue.map(source => source.id));
      let separatorAdvancePt: number | undefined;
      const searched = balanced && !recovery;
      const noticeChoice: ContinuationNoticeChoice = {};
      const acquire = (source: PageNoteSource, columnIndex: number, firstInColumn: boolean, availablePt: number) => {
        const column = columns[columnIndex]!;
        const noteLocation = Object.freeze({ ...location, section,
          availableBounds: Object.freeze({ ...location.availableBounds, xPt: column.xPt, widthPt: column.wPt }),
        });
        const result = acquireNoteColumnPartition(session, {
          kind: 'footnote', referenceIds: Object.freeze([source.id]), pageIndex, section,
          firstOnPage: firstInColumn, continuing: continuingPage,
          referencePageIndexOf: footnoteReferencePageIndexOf,
          ...(columnIndex > 0 && firstInColumn && separatorAdvancePt !== undefined
            ? { blankLeadingAdvancePt: separatorAdvancePt } : {}),
          ...(reserves[pageIndex]?.footnoteTopsPt ? { plannedTopsPt: reserves[pageIndex]!.footnoteTopsPt } : {}),
          container: { id: `${band}:${columnIndex}`, kind: 'footnote', capacity: 'unbounded', bounds: {
            xPt: column.xPt, yPt: 0, widthPt: column.wPt, heightPt: section.geometry.pageHeight,
          } },
        }, source.cursor, availablePt, partitionFootnote,
        columnIndex === columns.length - 1
          ? continuationNoticeFor(noteLocation, column.wPt, false, true) : undefined,
        recoveryAllowed('footnote', [source.id]) && capacityPt === maximumPt && firstInColumn ? 'overflow' : undefined, note => {
          if (columnIndex === 0 && firstInColumn) separatorAdvancePt = note.leading?.advancePt ?? note.story.flowBounds.yPt - note.flowBounds.yPt;
        }, ownerRegion.writingMode === 'horizontal-tb' ? undefined
          : searched ? { choice: noticeChoice } : NOTICELESS_RETRY);
        return result;
      };
      const request = { sources: queue, columnCount: columns.length, capacityPt, acquire };
      // Overflow has no feasible common height. Flow the rejected group in
      // source order; its retained ink must never become a search ceiling in
      // the unchanged ordinary balancing algorithm.
      return searched ? balancePageNoteArea(request) : flowPageNoteArea(request);
    };
    incomingTailSourceIds = new Set(sources.map(source => source.id));
    return new PageNoteController(sources, maximumPt, build, services.allowFootnoteContinuation === true,
      ids => recoveryAllowed('footnote', ids),
      (ids, error) => { throw new NoteOverflowRecoveryRequired('footnote', ids, error); }, behind);
  };
  modernFootnoteAdmission = (ids, mandatoryUnit) => {
    if (!pageLocalNotes || ids.length === 0) return undefined;
    // The band of a one-column page that upright tables start is decided
    // by admitPageStartNotes: the notes referred to later on the page join
    // that band, not a page-wide area that would replace it.
    if (oneColumnStartPage === state.flow.pageIndex) return undefined;
    // Likewise on a one-column page that already holds the notes carried
    // to it (placePendingFootnoteContinuations), which no page-wide area
    // has taken over: a later note joins their band.
    if (!noteController && pageNotesOwnedByOneColumn()
      && (footnoteLayoutsByPage.get(state.flow.pageIndex)?.length ?? 0) > 0) return undefined;
    mode15NoteOwner ??= acquisitionLocation(state);
    // A single-column owner uses ordinary band admission. Table sizing may
    // discover references in rows that the final, smaller fragment discards.
    // Reserve their notes for the fit trial and commit only the retained rows.
    if (mode15NoteOwner.section.columns.length === 1) return undefined;
    if (!noteController) {
      modernIncomingCount = 0;
      noteController = createModernController(Object.freeze([]));
    }
    return noteController.discover(ids, mandatoryUnit);
  };
  openModernIncomingNotes = () => {
    if (!pageLocalNotes) return false;
    mode15NoteOwner = acquisitionLocation(state);
    if (mode15NoteOwner.section.columns.length === 1) return false;
    // The plan sees the front of the queue only: a prefix its flow at full
    // capacity (the plan's first evaluation, whose frontier every later
    // trial stays within, balancePageNoteArea) does not run past, grown
    // until it does not or holds the whole queue. The notes behind such a
    // prefix cannot reach this page, and a reference the page discovers
    // queues behind them either way, so the plan and every trial of it are
    // those of the whole queue. Its work is then in the notes the page
    // reaches, not in the queue (#2377). The notes behind the prefix still
    // count where the whole queue does: a recovery permission of any of
    // them makes the page's flow unbalanced, they join an evaluation-limit
    // failure, and the page records its query of each (recoveryAllowed),
    // once per note: a later page cannot lower the first query page.
    const queued = pendingFootnotes.takeUnvisited().map(note => note.id);
    if (queued.length > 0) recoveryAllowed('footnote', queued);
    const open = pendingFootnotes.snapshot();
    const permitted = (notePolicy?.permittedSince(0) ?? []).flatMap(({ kind, id }) =>
      kind === 'footnote' && pendingFootnotes.waitedAt(open, id) ? [id] : []);
    for (let count = Math.min(pendingFootnotes.size, 16); ; count = Math.min(pendingFootnotes.size, count * 4)) {
      modernIncomingCount = count;
      const sources = Object.freeze(Array.from({ length: count }, (_, index) => pendingFootnotes.at(index)!));
      const inPrefix = new Set(sources.map(source => source.id));
      noteController = createModernController(sources, Object.freeze({
        recovery: permitted.some(id => !inPrefix.has(id)),
        ids: () => pendingFootnotes.entries(open).slice(count).map(note => note.id),
      }));
      if (count === pendingFootnotes.size || noteController.area.progress.sourceIndex < count) break;
    }
    if (noteController.area.chunks.length === 0) {
      throw new NoteOverflowRecoveryRequired('footnote', pendingFootnotes.entries().map(note => note.id),
        new NoteCapacityExceededError('footnote', state.flow.pageIndex, pageFootnoteBandId(state.flow.pageIndex)));
    }
    installModernNoteArea();
    return true;
  };
  resetNotePage = () => {
    noteController = undefined;
    liveNoteLayoutsById.clear();
    mode15NoteOwner = undefined; incomingTailSourceIds = new Set();
  };
  beforeNotePageClose = () => noteController?.beforePageClose();
  capturePageCheckpoint(0);
  yield* prescanPageAnchors(state, 0);

  let replayIncomingNotes = false;
  // WORD_STORY_NARROWED_BAND_ROW_FIRST_UNIT: the last block of the body is a
  // row placed whole past a story-narrowed band, which ends its page; the
  // document-end notes start the next one.
  let wholeRowEndsLastBodyPage = false;
  for (;;) {
    try {
      wholeRowEndsLastBodyPage = false;
      let keptHostFloatEndsPage = false;
      // WORD_PAGE_BREAK_LINE_OCCUPANCY: the break or section start right
      // after a block that ended its page (a float kept at a region start, a
      // row placed whole past the band), which keeps its earlier transition.
      let breakLineDeclinedEntryIndex = -1;
      // WORD_PAGE_BREAK_LINE_OCCUPANCY: the last page of a hidden table
      // overflow charged more than one continuation page.
      let severalPageOverflowEndPage = -1;
      // WORD_PAGE_BREAK_LINE_OCCUPANCY (word-page-break-line-occupancy): place
      // the line a page break shares with its own paragraph mark before the
      // break applies. Where the line does not fit the space left on a page
      // (or column) that already has content, the paragraph moves on and
      // breaks there. A page without content holds the line whatever its
      // height, as it holds any line. A page that a hidden table overflow
      // reaches has no content until a block lands on it (#2505 r6 B4-br: a
      // break paragraph right after the table breaks there). The line is
      // measured by the line breaker as an empty paragraph of the mark, so
      // its font, lineRule and document grid decide its height.
      // The earlier path (no line, one transition) is kept, together with
      // the paragraph's pageBreakBefore, which then folds into the break as
      // before: in vertical sections (unmeasured); for a kept host float that
      // ends the page; on the last page of an overflow charged more than one
      // continuation page, whose count extrapolates
      // word-over-page-cell-break-occupancy beyond its measured one page, so
      // that Word charges one page (mode 15) or none there (#2505 r6/r7) and a
      // break moved on such a page would land a page after Word's; and for a
      // page break directly followed by a page-advancing section start
      // (outgoing continuous or nextColumn section), where the incoming start
      // advances the page again (unmeasured).
      const placeBreakLine = function* (
        entryIndex: number,
        entry: Extract<BodyLayoutInput['sequence'][number], { kind: 'authored-break' | 'begin-section' }>,
      ): Generator<number, boolean, void> {
        const { breakLine: line, breakLineStartsPage: startsPage, source, breakLineFamilies: families } = entry;
        if (!line || keptHostFloatEndsPage || entryIndex === breakLineDeclinedEntryIndex
          // Break lines take no part in font demand: a line is measured only
          // with faces visible content already demands, so its face is one
          // the earlier path loads too; otherwise the earlier path.
          || !session.breakLineFamiliesDemanded?.(families ?? [])
          || state.flow.pageIndex === severalPageOverflowEndPage
          || !session.measureLeadingColumnBreakLine
          || activeRegion(state).writingMode !== 'horizontal-tb'
          // Multi-column sections and column breaks keep the earlier path,
          // for the whole document. #2505 r12 shows the line moving from a
          // full column to the next, but what occupies a column the flow
          // entered at a column break is unmeasured.
          // A document with any multi-column section or any body column
          // break places no break line at all (no control has either beside
          // an applied line); asked only of a candidate that gets here.
          || documentHasColumns(input)
          || activeRegion(state).section.columns.length > 1
          // A region a continuous section opened below earlier content, with
          // the break at its start: no control measured it, so the earlier
          // path is kept, decided before any transition (pageBreakBefore
          // included) is committed.
          || (state.flow.pageHasContent
            && atMostWithinLayoutPrecision(state.flow.cursorBlockPt, state.flow.regionStartBlockPt))
          // A float wrap exclusion anywhere on the page (any wrap type,
          // margins and outdents included) could move or shorten the probe,
          // whose wrap clearance would then be charged as line extent; no
          // control has a float there, so the earlier path is kept. Decided
          // before any transition, pageBreakBefore included. The page that
          // pageBreakBefore opens is never probed: it has no content, so it
          // holds the line unmeasured (below), and only this page can be.
          || session.breakLineProbeObstructed?.(acquisitionLocation(state)) !== false
          // A page (or column) that holds a note reserve, a footnote
          // reference or a pending note continuation: the probe's room is
          // reduced by notes no control measured, so the earlier path.
          // Decided before any transition.
          || state.footnoteReservePt > 0
          || pendingFootnotes.size > 0
          || hasFootnoteReferenceOnPage(state.flow.pageIndex)
          // Endnotes: any in the document (their references are not
          // tracked per page here).
          || (input.endnoteIds?.length ?? 0) > 0
          || columnBandReservesByPage.has(state.flow.pageIndex)
          || (noteController?.area.heightPt ?? 0) > 0) return false;
        // §17.3.1.23: the paragraph starts its page, then holds the line
        // there (#2505 r12).
        if (startsPage) {
          const pageStart = applyAuthoredBreak(state.flow, 'pageBreakBefore');
          if (pageStart.events.length > 0) yield* commitTransition(pageStart, entryIndex);
        }
        // A page without content holds the line whatever its height.
        if (!state.flow.pageHasContent) return true;
        const location = acquisitionLocation(state);
        // The probe measures only the mark. For preserved spaces the cursor
        // already includes the previous after, so charge only the difference
        // (possibly negative when contextual spacing removes that after).
        const after = previousParagraph?.spaceAfterPt ?? 0;
        const gap = entry.kind === 'authored-break' && entry.breakLineSpaces
          ? paragraphGapPt(previousParagraph, line, after, line.spaceBefore, paragraphGapFoldOf(compat)) - after
          : 0;
        const extent = session.measureLeadingColumnBreakLine(line, source, location) + gap;
        if (!atMostWithinLayoutPrecision(extent, location.availableBounds.heightPt)) {
          yield* commitTransition(advanceColumnOrPage(state.flow, 'overflow'), entryIndex);
        }
        return true;
      };
      if (replayIncomingNotes) {
        replayIncomingNotes = false;
        placePendingFootnoteContinuations();
      }
  for (let entryIndex = restartEntryIndex; entryIndex < input.sequence.length; entryIndex += 1) {
    const resumed = resumeEntry?.entryIndex === entryIndex ? resumeEntry : undefined;
    resumeEntry = undefined;
    currentEntryResume = () => ({ kind: 'entry', entryIndex });
    // Suspension point. `state.pages.length` is the committed page count, which
    // is what a progressive driver reports; a synchronous driver discards it.
    observer?.onPageDrafts?.(state.pages);
    yield state.pages.length;
    // Resume after the scheduler has had the chance to yield to the host. A
    // first publication must never run in the same uninterrupted task as the
    // layout work that produced it, otherwise the browser cannot paint it.
    if (observer?.shouldPublish(state.pages.length)) {
      processedEntries = entryIndex;
      observer.publish(paginationPassResult(
        state,
        owners,
        session,
        allocations,
        footnoteReserveByPage,
        footnoteLayoutsByPage,
        footnoteHostShiftsByPage,
        [],
        [],
        frameObservations,
      ), entryIndex, notePublicationPageLimit);
    }
    const entry = input.sequence[entryIndex]!;
    if (entry.kind === 'consume-source') {
      continue;
    }
    // WORD_PAGE_BREAK_LINE_OCCUPANCY: a split mark the break line replaces.
    if (entryIndex === skippedSplitMarkEntryIndex) continue;
    if (entry.kind === 'authored-break') {
      // WORD_SPLIT_FOOTNOTE_ENDS_TEXT: also a paragraph of only a page break.
      if (entry.break === 'page' && entry.breakLine && splitFootnoteEndsText()) {
        yield* commitTransition(advanceColumnOrPage(state.flow, 'overflow'), entryIndex, true);
      }
      // A split mark retained in the model (§14.8.3.38) follows the break;
      // the transition after them both decides whether the line applies.
      const splitMark = entry.breakLineSplitMark === true;
      // The line applies only before a measured successor; the same resolved
      // entry is the destination page's standalone start below.
      const successor = entry.break === 'page' && entry.breakLine
        ? effectiveBreakLineSuccessor(input.sequence, entryIndex, splitMark,
          entry.breakLineSpaces || entry.sectionStartReplacesBreak ? state.flow.pageIndex : undefined)
        : 'decline';
      const lineApplies = successor !== 'decline'
        && (yield* placeBreakLine(entryIndex, entry));
      previousParagraph = null;
      // Compatibility mode 15 ignores the split mark where the line applies
      // (#2505 r9); elsewhere the mark is laid out as before.
      skippedSplitMarkEntryIndex = splitMark && lineApplies ? entryIndex + 1 : -1;
      // Leave the transition to the section entry when it owns the break.
      if (entry.sectionStartReplacesBreak || lineApplies && typeof successor === 'number' && input.sequence[successor - 1]?.kind === 'begin-section') continue;
      const pageIndexBeforeBreak = state.flow.pageIndex;
      const region = activeRegion(state);
      if (entry.break === 'page' && entry.origin === 'authored'
        && owners.get(region.sectionOccurrenceId)!.pageNumbering.start !== null) {
        state = recordPageBreakContent(state, bodyFlowDomainId(state.flow.pageIndex, region.id, state.flow.columnIndex));
      }
      if (entry.leadingLine && compat.leadingColumnBreakLine && !keptHostFloatEndsPage
        && session.measureLeadingColumnBreakLine
        && followingColumnIndex(state.flow) !== undefined
        && region.writingMode === 'horizontal-tb' && region.section.grid.kind === 'none') {
        const location = acquisitionLocation(state);
        const extent = session.measureLeadingColumnBreakLine(entry.leadingLine, entry.source, location);
        // The speculative balancing target may already end at the cursor.
        // Admission uses the physical region and its active note reserve.
        const blockEnd = state.flow.cursorBlockPt + extent;
        if (blockEnd <= region.blockEndPt - state.footnoteReservePt) {
          // The outgoing line affects a following continuous boundary.
          // Neither the outgoing cursor nor the next column's start moves.
          state = Object.freeze({
            ...state,
            flow: Object.freeze({
              ...state.flow,
              leadingBreakColumnEdgePt: Math.max(
                state.flow.leadingBreakColumnEdgePt ?? 0, blockEnd,
              ),
            }),
          });
        }
      }
      const breakTransition = keptHostFloatEndsPage
        ? advanceToPage(state.flow, state.flow.section, 'explicit-break')
        : applyAuthoredBreak(state.flow, entry.break, entry.parity);
      const standaloneStart = entry.break === 'page'
        && entry.origin === 'authored'
        && entry.parity === undefined
        && breakTransition.state.pageIndex !== pageIndexBeforeBreak
        ? (lineApplies && typeof successor === 'number' ? successor : entryIndex + 1)
        : null;
      // WORD_INLINE_BREAK_CONTINUATION: also after a break that ends a
      // paragraph with text. This is decided before the transition commits so
      // the destination page's checkpoint holds it for a replay of that page.
      standaloneHardPageStartEntryIndex = standaloneStart;
      yield* commitTransition(breakTransition, entryIndex + 1);
      keptHostFloatEndsPage = false;
      continue;
    }
    if (entry.kind === 'begin-section') {
      previousParagraph = null;
      // WORD_PAGE_BREAK_LINE_OCCUPANCY: the break line of a paragraph whose
      // page break this page-advancing start stands for (#2505 r12: the line
      // moves on as before a page break, and the section starts on the page
      // after the one that holds it).
      // Only a nextPage start (#2505 r12): the others resolve their own
      // transition (a column, a parity page) and keep the earlier path.
      // The incoming section must be one horizontal column, and what it lays
      // out first a measured successor (#2505 r12 sectLast: text).
      if (entry.section.startType === 'nextPage' && entry.breakLine) {
        const incomingSection = sectionContextForPage(entry.section, state.flow.pageIndex);
        if (incomingSection.columns.length <= 1
          && sectionWritingMode(incomingSection) === 'horizontal-tb'
          && effectiveBreakLineSuccessor(input.sequence, entryIndex, false) !== 'decline') {
          yield* placeBreakLine(entryIndex, entry);
        }
      }
      const currentWritingMode = sectionWritingMode(activeRegion(state).section);
      const incomingWritingMode = sectionWritingMode(
        sectionContextForPage(entry.section, state.flow.pageIndex),
      );
      const currentPhysical = uprightPhysicalExtent({
        widthPt: activeRegion(state).section.geometry.pageWidth,
        heightPt: activeRegion(state).section.geometry.pageHeight,
      }, currentWritingMode);
      const incomingContext = sectionContextForPage(entry.section, state.flow.pageIndex);
      const incomingPhysical = uprightPhysicalExtent({
        widthPt: incomingContext.geometry.pageWidth,
        heightPt: incomingContext.geometry.pageHeight,
      }, incomingWritingMode);
      // §17.6.20 changes the logical page frame; one physical page cannot own
      // section regions whose logical axes use different writing modes.
      const continuousFrameChanges = entry.section.startType === 'continuous'
        && (currentWritingMode !== incomingWritingMode
          || currentPhysical.widthPt !== incomingPhysical.widthPt
          || currentPhysical.heightPt !== incomingPhysical.heightPt);
      const effectiveStartType = keptHostFloatEndsPage || continuousFrameChanges
        ? 'nextPage' : entry.section.startType;
      keptHostFloatEndsPage = false;
      // WORD_PAGE_SECTION_AFTER_FOOTNOTE_TAILS: a section with a page start
      // waits until the note tails of the outgoing section end; their pages
      // keep the outgoing section's geometry and hold no body text.
      if (pendingFootnotes.size > 0
        && effectiveStartType === entry.section.startType
        && wordPageSectionDrainsFootnoteTails(
          compat,
          entry.section.startType,
          currentWritingMode === 'horizontal-tb' && incomingWritingMode === 'horizontal-tb',
        )) {
        // A replayed tail page re-enters here with what is left of the queue.
        const recorded = drainedFootnotesBySection.get(entryIndex);
        const earlier = recorded !== undefined && recorded.fromPageIndex < state.flow.pageIndex
          ? recorded : null;
        recordDrainedFootnotes(entryIndex, {
          fromPageIndex: earlier?.fromPageIndex ?? state.flow.pageIndex,
          ids: new Set([...(earlier?.ids ?? []), ...pendingFootnotes.entries().map(note => note.id)]),
          pageIndex: -1,
        });
        yield* drainPendingFootnotes(entryIndex);
      } else {
        // An earlier page was laid out again and left no tail waiting here.
        forgetDrainedFootnotes(entryIndex);
      }
      const incomingInterval = pageBodyInterval(
        entry.section,
        state.flow.pageIndex,
        reserves[state.flow.pageIndex] ?? { top: 0, bottom: 0 },
      );
      const notesBeforeBoundary = hasFootnoteReferenceOnPage(state.flow.pageIndex);
      // WORD_CONTINUOUS_SECTION_FOOTNOTE_PAGE separates the mode15 observation
      // from the normative WW8 compatibility flag and its later-reference limit.
      const mayShareFootnotePage = wordContinuousSectionMayShareFootnotePage(
        compat, pageHasColumnFootnoteBands(state.flow.pageIndex));
      const boundaryPage = state.flow.pageIndex;
      yield* commitTransition(
        beginSection(
          state.flow,
          flowSection(entry.section, state.flow.pageIndex),
          effectiveStartType,
          {
            parityBlank: sectionBlankKind(entry.section, outgoingNumber),
            hasFootnoteReferenceOnCurrentPage: notesBeforeBoundary && !mayShareFootnotePage,
            incomingPageContentStartBlockPt: incomingInterval.blockStartPt,
            incomingPageContentEndBlockPt: incomingInterval.blockEndPt,
          },
        ),
        entryIndex + 1,
      );
      const drained = drainedFootnotesBySection.get(entryIndex);
      if (drained !== undefined) drained.pageIndex = state.flow.pageIndex;
      if (notesBeforeBoundary && mayShareFootnotePage && !compat.continuousSectionKeepsFootnotePage
        && effectiveStartType === 'continuous' && state.flow.pageIndex === boundaryPage) {
        continuousSectionNotePage = boundaryPage;
      }
      continue;
    }
    const block = entry.kind === 'adjacent-table-group' ? entry : entry.block;
    if (block.kind === 'paragraph' && block.sectionMarkRole === 'collapse-mark') continue;
    // WORD_SPLIT_FOOTNOTE_ENDS_TEXT
    if (!resumed && splitFootnoteEndsText()
      && !(block.kind === 'paragraph' && block.textFrameMember)) {
      yield* commitTransition(advanceColumnOrPage(state.flow, 'overflow'), entryIndex, true);
    }
    if (block.kind === 'paragraph') {
      if (block.pageBreakBefore && resumed?.kind !== 'paragraph') {
        yield* commitTransition(
          applyAuthoredBreak(state.flow, 'pageBreakBefore'),
          entryIndex,
        );
      }
      if (!resumed && !keptHostFloatEndsPage) markFlow(entryIndex, block);
      const previousAfterPt = previousParagraph?.spaceAfterPt ?? 0;
      const spacing = resumed?.kind === 'paragraph'
        ? { suppressBefore: resumed.suppressBefore, overlap: 0 }
        : paragraphGapAdjustment(previousParagraph, block, previousAfterPt,
          block.spaceBeforePt,
          paragraphGapFoldOf(compat));
      // WORD_TEXT_FRAME_PRECEDING_TEXT_PUSH: the preceding in-flow cursor,
      // including its space after, anchors every frame member. Only the next
      // in-flow paragraph consumes that after/before overlap, once.
      if (resumed?.kind !== 'paragraph' && !block.textFrameMember && spacing.overlap > 0) {
        state = Object.freeze({
          ...state,
          flow: Object.freeze({
            ...state.flow,
            cursorBlockPt: Math.max(
              state.flow.regionStartBlockPt,
              state.flow.cursorBlockPt - spacing.overlap,
            ),
          }),
        });
      }
      let cursor: ParagraphFragmentCursor | null = resumed?.kind === 'paragraph'
        ? resumed.cursor : Object.freeze({ boundary: null });
      currentEntryResume = () => ({ kind: 'paragraph', entryIndex, cursor, suppressBefore: spacing.suppressBefore });
      // A text-anchored frame takes no flow space, so the next in-flow
      // paragraph collapses its spacing against the text before the frames
      // (WORD_TEXT_FRAME_PRECEDING_TEXT_PUSH).
      const sectionStart = input.sequence[entryIndex - 1];
      const opensContinuousSection = sectionStart?.kind === 'begin-section'
        && sectionStart.section.startType === 'continuous';
      // WORD_AUTOMATIC_COLUMN_TOP_SPACING, WORD_STANDALONE_HARD_PAGE_BREAK_TOP_SPACING:
      // the whole space after above counts, also what the region bottom cut.
      // Word's rule: sources that keep the empty paragraph at a section end
      // are not measured and keep the whole space before.
      const regionTopFoldPt = (): number => {
        if (compat.sectionEndKeepsEmptyParagraph) return 0;
        const gap = paragraphGapAdjustment(previousParagraph, block,
          previousAfterPt + (previousParagraph?.cutSpaceAfterPt ?? 0), block.spaceBeforePt, paragraphGapFoldOf(compat));
        return gap.suppressBefore ? block.spaceBeforePt : gap.overlap;
      };
      // Space after left inside the last fragment's flow charge, when the
      // region bottom cut part of it.
      let cutSpaceAfterPt = 0;
      // WORD_HOST_FLOAT_BOTTOM_MARGIN_DEFERRAL: the paragraph's last accepted
      // line starts its region and keeps a crossing float, so the page ends
      // after it, before the next block.
      let hostFloatRegionEndsAfterParagraph = false;
      while (cursor) {
        const fragmentStartKey = paragraphFragmentStartKey(cursor);
        let location = acquisitionLocation(state);
        const acquisitionRequest = Object.freeze({
          input: block,
          location,
          availableInlineExtentPt: location.availableBounds.widthPt,
          suppressSpaceBefore: cursor.boundary !== null
            || spacing.suppressBefore
            || (
              cursor.boundary === null
              // WORD_AUTOMATIC_PARAGRAPH_TOP_SPACING: the measured contents.
              && (block.inkless === true || block.onlyTextualContent === true
                || block.onlyTextAndPictures === true)
              && opensAutomaticFlowRegion(entryIndex)
            )
            || (
              // Keep-with-next relocation owns a separate, content-independent
              // leading-spacing rule for the complete group.
              cursor.boundary === null
              && block.keepNext
              && block.inkless !== true
              && opensAutomaticFlowRegion(entryIndex)
            )
            || (
              cursor.boundary === null
              && block.pageBreakBefore
              && compat.pageBreakBeforeSuppressesTopSpacing
              && !opensContinuousSection
              && !state.flow.pageHasContent
            )
            || (
              cursor.boundary === null
              && !block.pageBreakBefore
              && !state.flow.pageHasContent
              && standaloneHardPageStartEntryIndex === entryIndex
            ),
          ...(cursor.boundary === null && !block.textFrameMember && (opensAutomaticColumn(entryIndex)
            || (block.pageBreakBefore && !state.flow.pageHasContent))
            ? { foldedSpaceBeforePt: regionTopFoldPt() } : {}),
          continuation: cursor,
        });
        let acquired = session.measureParagraph(acquisitionRequest);
        if (acquired.placement) {
          const notes = footnoteAdmission(
            acquired.layout,
            location.availableBounds.widthPt,
            acquired.retainedFootnoteReferenceIds,
          );
          const relocationExtentPt = acquired.relocationBlockExtentPt;
          const admissionChargePt = acquired.placement.sectionFlowOwnership === 'page'
            ? notes.reservePt
            : (relocationExtentPt ?? acquired.blockExtentPt) + notes.reservePt;
          assertAdmission(notes.ids, notes.reservePt, admissionChargePt);
          // The footnote band is physical-page global; spare room in the active
          // column cannot authorize a reserve that clips a deeper prior column.
          const reserveInvadesCommittedPageContent =
            footnoteReserveInvadesCommittedPageContent(notes.reservePt);
          if (
            (
              !atMostWithinLayoutPrecision(admissionChargePt, location.availableBounds.heightPt)
              || reserveInvadesCommittedPageContent
            )
            && (atMostWithinLayoutPrecision(admissionChargePt, notes.reservePt > 0 ? freshNotePageExtent(state) : freshPageExtent(state))
              || (recoveryAllowed('footnote', notes.ids) && notes.reservePt > freshNotePageExtent(state)))
            && pageCanGainSpaceByRelocating()
          ) {
            if (block.framed === 'drop-cap') takeDropCapsAlong(entryIndex);
            yield* commitTransition(
              reserveInvadesCommittedPageContent
                ? advanceToPage(state.flow, state.flow.section, 'overflow')
                : advanceColumnOrPage(state.flow, 'overflow'),
              entryIndex,
            );
            continue;
          }
          if (block.framed === 'drop-cap' && acquired.relocationBlockExtentPt !== undefined
            && dropCapRunStart(entryIndex) === entryIndex) {
            // Nothing stands above it, whatever notes the page holds.
            const startsColumn = !pageCanGainSpaceByRelocating()
              || atMostWithinLayoutPrecision(location.cursorPt.yPt, state.flow.regionStartBlockPt);
            if (!startsColumn && dropCapsLeaving.has(keptRunKey(entryIndex))) {
              yield* commitTransition(advanceColumnOrPage(state.flow, 'overflow'), entryIndex);
              continue;
            }
            placedDropCaps = Object.freeze({
              firstEntryIndex: entryIndex, column: acquisitionLocation(state).flowDomainId, startsColumn,
            });
          }
          if (acquired.frameCarry && frameRunDeferred(acquired.frameCarry.runKey)) {
            yield* commitTransition(advanceColumnOrPage(state.flow, 'overflow'), entryIndex);
            continue;
          }
          if (acquired.frameCarry) {
            const frameDomainId = acquisitionLocation(state).flowDomainId;
            if (pendingFrameRun?.runKey !== acquired.frameCarry.runKey) {
              pendingFrameRun = Object.freeze({
                runKey: acquired.frameCarry.runKey,
                framesPageIndex: state.flow.pageIndex,
                framesFlowDomainId: frameDomainId,
                framesAfterContent: state.flow.pageHasContent,
              });
            }
            frameObservations.push(Object.freeze({
              nodeId: bodyOccurrenceKey(block.source, frameDomainId, fragmentStartKey),
              pageIndex: state.flow.pageIndex,
              flowDomainId: frameDomainId,
              meetsEarlierContent: frameMeetsEarlierFlowContent(
                state, frameDomainId, acquired.frameCarry,
              ),
              carry: acquired.frameCarry,
            }));
          }
          // A placed frame still paints its retained references despite a zero flow
          // charge, so note ownership is committed with the accepted occurrence.
          state = acceptPageNode(
            state,
            acquired.layout,
            block.source,
            acquired.blockExtentPt,
            fragmentStartKey,
            acceptedOccurrenceIds,
            allocations,
            acquired.placement,
          );
          commitFootnotes(notes.ids, notes.layouts, notes.continuations);
          if (acquired.flowRegistryDelta) {
            session.commitFlowRegistryDelta(acquired.flowRegistryDelta);
          }
          cursor = null;
          session.moveAcquisitionCursor(acquisitionLocation(state));
          continue;
        }
        // A same-page column reaching the physical bottom has the same edge;
        // a balanced/shortened column, footer or existing note band does not.
        const region = activeRegion(state);
        const physicalBodyBottomPt = region.section.geometry.pageHeight
          - Math.abs(region.section.geometry.marginBottom);
        const unreservedBodyBottomPt = region.writingMode === 'horizontal-tb'
          && activeBlockEndPt(state) === physicalBodyBottomPt
          && (reserves[state.flow.pageIndex]?.bottom ?? 0) === 0
          && state.footnoteReservePt === 0
          ? physicalBodyBottomPt : undefined;
        // WORD_HOST_FLOAT_BOTTOM_MARGIN_DEFERRAL is measured at the physical
        // body bottom, in single- and multi-column regions.
        const hostFloatDeferralRegion = compat.hostFloatBottomMarginDeferral
          && unreservedBodyBottomPt !== undefined;
        // WORD_AUTO_MULTIPLE_LINE_PAGE_FIT is measured at this edge and at
        // the edge a tall footer raised (not one raised for the page's
        // notes, `noteLift`), and in a tbRl section at the left margin its
        // pages end at.
        const reserve = reserves[state.flow.pageIndex];
        const noteFreeBodyBottom = unreservedBodyBottomPt !== undefined
          || (region.writingMode === 'horizontal-tb'
            ? (reserve?.bottom ?? 0) > 0 && !reserve?.noteLift
            : region.writingMode === 'vertical-rl' && (reserve?.bottom ?? 0) === 0)
          && activeBlockEndPt(state) === state.flow.pageContentEndBlockPt
          && state.footnoteReservePt === 0;
        // WORD_GRID_LINE_CONTENT_FIT_ADMISSION is measured at these edges too.
        const gridLineBodyBottomPt = noteFreeBodyBottom ? activeBlockEndPt(state) : undefined;
        // WORD_KEEP_NEXT_SPLIT: the keep set does not fit here, and moves
        // unless this paragraph, its last member that can be cut, is.
        let keepNextCut = false;
        // Only a covered-page drain can leave the first usable body band
        // of this paragraph partially occupied by its own deferred note.
        // WORD_KEEP_NEXT_SPLIT judges the lines left over in the next column
        // of the page as it judges a whole paragraph.
        if (block.keepNext && (cursor.resumedAfterDeferredNote
          ? pageCanGainSpaceByRelocating()
          : (cursor.boundary === null || (compat.keepNextSplit !== 'none' && region.writingMode === 'horizontal-tb'))
            && state.flow.pageHasContent)) {
          let keepSetExtentPt = acquired.blockExtentPt;
          // `word-vertical-section-upright-block-table`: the wrapped
          // drawings the keep set's paragraphs anchor, not committed yet: an
          // upright block table the keep set ends with is placed against
          // them (uprightPrecedingDrawings). Collected only where tables
          // are upright, as the lists each paragraph gives, and put
          // together once, for the table.
          const collectsKeepSetDrawings = activeRegion(state).writingMode !== 'horizontal-tb';
          const keepSetDrawings: Array<readonly LayoutRect[]> = [];
          if (collectsKeepSetDrawings) {
            const own = uprightPrecedingDrawings(acquired.flowRegistryDelta?.floats?.entries, acquired.layout);
            if (own.length > 0) keepSetDrawings.push(own);
          }
          let previousKeepParagraph = block;
          const keepSetReferenceIds = new Set(footnoteIdsInRetainedSlice(acquired.layout));
          let terminalGridParagraph: ParagraphLayout | undefined;
          let terminalWholeParagraphHasPlacements = true;
          let terminalLeadExtentPt = 0;
          // WORD_AUTO_MULTIPLE_LINE_PAGE_FIT: what the terminal's extent
          // lacks of the whole line on a fresh page, whose bottom is not
          // judged here.
          let terminalFreshExtraPt = 0;
          let terminalCompletes = false;
          let hasTerminalBlock = false;
          let terminalStartsFreshRegion = false;
          // The box of an upright table the keep set ends with, and the
          // notes the tables placed with it refer to.
          let terminalUprightEndPt: number | undefined;
          let terminalUprightReferenceIds: readonly string[] = [];
          let keepSetBlockedByDeferral = false;
          // WORD_KEEP_NEXT_ROW: the set as it ends with the first table it
          // runs through, taken where no page holds all of it.
          let endingWithTable: Readonly<{ extentPt: number; leadExtentPt: number; ids: readonly string[]; startsFreshRegion: boolean }> | undefined;
          let lastMemberIsTable = false;
          let partsPageStart = false;
          let startsFreshPage = false;
          // Measured in horizontal text only.
          const cutsKeptParagraphs = compat.keepNextSplit !== 'none' && !collectsKeepSetDrawings;
          // WORD_LONG_KEEP_NEXT_RUN: the run up to here and what it is kept
          // with are paragraphs, none of which can be cut.
          let plainRun = cutsKeptParagraphs && !block.textFrameMember && !canBeCut(block, acquired.layout.lines.length);
          let runExceedsFreshPage = false;
          const awaitsLaterCut = cutsKeptParagraphs && canRecoverOnPage && !movesWholeWithNext.has(keptRunKey(entryIndex));
          let laterCutEntryIndex: number | undefined;
          let bridgeSuccessor = wordEmptyKeepNextBridgesSuccessor({
            keepNext: block.keepNext,
            inkless: block.inkless === true,
            undecoratedMark: isUndecoratedInklessMark(acquired.layout),
          });
          for (let nextIndex = entryIndex + 1; nextIndex < input.sequence.length; nextIndex += 1) {
            const nextEntry = input.sequence[nextIndex]!;
            if (nextEntry.kind === 'consume-source') continue;
            if (nextEntry.kind === 'authored-break' || nextEntry.kind === 'begin-section') break;
            const nextBlock = nextEntry.kind === 'adjacent-table-group'
              ? nextEntry
              : nextEntry.block;
            let suppressSpaceBefore = false;
            if (nextBlock.kind === 'paragraph') {
              // WORD_CONTINUOUS_SECTION_MARK_SPACING: a collapsed mark takes
              // no space here either; the section start that follows ends the set.
              if (nextBlock.sectionMarkRole === 'collapse-mark') continue;
              if (nextBlock.pageBreakBefore) break;
              const previousAfterPt = previousKeepParagraph.spaceAfterPt;
              const gap = paragraphGapAdjustment(previousKeepParagraph, nextBlock, previousAfterPt,
                nextBlock.spaceBeforePt, paragraphGapFoldOf(compat));
              suppressSpaceBefore = gap.suppressBefore;
              if (!nextBlock.textFrameMember) {
                keepSetExtentPt = Math.max(state.flow.regionStartBlockPt - location.cursorPt.yPt,
                  keepSetExtentPt - gap.overlap);
                previousKeepParagraph = nextBlock;
              }
            }
            // Advance by each continuing member's full measured extent, then
            // fold the next paragraph gap as ordinary placement does.
            const followingLocation = locationAfter(location, keepSetExtentPt);
            const following = session.measureFollowingBlock({
              input: nextBlock,
              location: followingLocation,
              availableInlineExtentPt: followingLocation.availableBounds.widthPt,
              suppressSpaceBefore,
              freshPageBlockExtentPt: freshPageExtent(state),
              lastColumnOfPage: inLastColumn(state),
              ...(nextBlock.kind !== 'paragraph' && keepSetDrawings.length > 0
                ? { precedingDrawings: Object.freeze(keepSetDrawings.flat()) } : {}),
              // The notes the keep set refers to take their reserve before
              // the table is placed, as when the flow reaches it.
              ...(nextBlock.kind !== 'paragraph' && keepSetReferenceIds.size > 0
                ? {
                    precedingFootnoteReservePt: footnoteAdmissionForIds(
                      [...keepSetReferenceIds], followingLocation.availableBounds.widthPt,
                    ).reservePt,
                  }
                : {}),
            });
            if (collectsKeepSetDrawings && following.precedingDrawings) {
              keepSetDrawings.push(following.precedingDrawings);
            }
            const continues = nextBlock.kind === 'paragraph'
              ? nextBlock.keepNext || bridgeSuccessor
              : following.keptWithNextBlock === true;
            bridgeSuccessor = false;
            // The terminal's first fragment under its own keepLines or widow
            // control, unless that fragment and its notes cannot fit a fresh
            // page anyway (then its first line, as without it).
            // WORD_AUTO_MULTIPLE_LINE_PAGE_FIT: decide whether this bottom
            // admits the terminal line's overhang before any extent is
            // chosen: only a body bottom without a footnote area that the
            // keep set's notes, with the terminal's own, leave so. Every
            // other region charges the reserved extents, as without the rule.
            const overhangAdmitted = (ids: readonly string[] | undefined): boolean =>
              noteFreeBodyBottom && footnoteAdmissionForIds(
                [...keepSetReferenceIds, ...ids ?? []], location.availableBounds.widthPt,
              ).reservePt === 0;
            const followingKeptLeadExtentPt = following.reservedKeptLeadExtentPt !== undefined
              && !overhangAdmitted(following.keptLeadFootnoteReferenceIds)
              ? following.reservedKeptLeadExtentPt : following.keptLeadExtentPt;
            const followingLeadContentExtentPt = following.reservedLeadContentExtentPt !== undefined
              && !overhangAdmitted(following.leadFootnoteReferenceIds)
              ? following.reservedLeadContentExtentPt : following.leadContentExtentPt;
            // The fresh-page comparisons charge the whole line.
            const freshKeptLeadExtentPt = following.reservedKeptLeadExtentPt ?? following.keptLeadExtentPt;
            const keptLead = !continues && freshKeptLeadExtentPt !== undefined
              && keepSetExtentPt + freshKeptLeadExtentPt + footnoteAdmissionForIds(
                [...keepSetReferenceIds, ...following.keptLeadFootnoteReferenceIds ?? []],
                location.availableBounds.widthPt,
              ).reservePt <= freshNotePageExtent(state);
            const keptLineCount = keptLead ? following.keptLeadParagraph?.lines.length ?? 1 : 1;
            // A proven anchor-line deferral on a line this keep set must hold
            // ends the page above it, like an overflow
            // (word-page-anchor-line-deferral).
            const keptLines = continues
              ? following.pageOwnedAnchorKeysByLine
              : following.pageOwnedAnchorKeysByLine?.slice(0, keptLineCount);
            if (keptLines?.some((keys) => anchorLineDeferred(keys))) {
              keepSetBlockedByDeferral = true;
            }
            const deferredHere = hostAnchorsDeferredHere(nextBlock.source);
            if (deferredHere.length > 0 && compat.hostAnchorLineDeferral === 'line'
              && (continues ? following.hostFloatsByLine : following.hostFloatsByLine?.slice(0, keptLineCount))
                ?.some((floats) => floats.some(({ key }) => deferredHere.includes(key)))) {
              keepSetBlockedByDeferral = true;
            }
            // The successor was acquired at its projected position, so its
            // host float and line bounds are already in page coordinates.
            if (hostFloatDeferralRegion && following.hostFloatsByLine
              && hostFloatBottomMarginPlan(following.hostFloatsByLine, unreservedBodyBottomPt!,
                continues ? undefined : keptLineCount).line !== undefined) {
              keepSetBlockedByDeferral = true;
            }
            lastMemberIsTable = nextBlock.kind !== 'paragraph';
            startsFreshPage ||= following.startsFreshPage === true;
            if (following.keptAboveRows && !keepSetBlockedByDeferral && startsColumnWithKept(entryIndex)) {
              partsPageStart = true;
              break;
            }
            if (continues && lastMemberIsTable) {
              endingWithTable ??= {
                extentPt: keepSetExtentPt + following.leadContentExtentPt,
                leadExtentPt: following.leadContentExtentPt,
                ids: [...keepSetReferenceIds, ...following.leadFootnoteReferenceIds ?? []],
                startsFreshRegion: following.startsFreshRegion === true,
              };
              if (following.startsFreshRegion) terminalStartsFreshRegion = true;
            }
            if (awaitsLaterCut && !keepSetBlockedByDeferral && nextBlock.kind === 'paragraph'
              && nextBlock.keepNext && !nextBlock.keepLines && !nextBlock.textFrameMember) {
              const fitsHere = (extentPt: number, ids: readonly string[] = []): boolean => atMostWithinLayoutPrecision(
                keepSetExtentPt + extentPt + footnoteAdmissionForIds(
                  [...keepSetReferenceIds, ...ids], location.availableBounds.widthPt).reservePt,
                location.availableBounds.heightPt);
              if (fitsHere(following.fullExtentPt - nextBlock.spaceAfterPt, following.fullFootnoteReferenceIds)) {
                if (compat.keepNextSplit === 'last-lines'
                  && canBeCut(nextBlock, following.lineCount ?? 1)) laterCutEntryIndex = nextIndex;
              } else if (fitsHere(freshKeptLeadExtentPt ?? following.reservedLeadContentExtentPt
                ?? following.leadContentExtentPt, following.keptLeadFootnoteReferenceIds ?? following.leadFootnoteReferenceIds)) {
                laterCutEntryIndex = nextIndex;
                break;
              }
            }
            keepSetExtentPt += continues
              ? following.fullExtentPt
              : keptLead ? followingKeptLeadExtentPt! : followingLeadContentExtentPt;
            const referenceIds = continues
              ? following.fullFootnoteReferenceIds
              : keptLead ? following.keptLeadFootnoteReferenceIds : following.leadFootnoteReferenceIds;
            referenceIds?.forEach((id) => keepSetReferenceIds.add(id));
            if (!continues) {
              terminalUprightEndPt = following.uprightBlockEndPt;
              terminalUprightReferenceIds = following.fullFootnoteReferenceIds ?? [];
              // The fragment the selector charges with the grid allowance.
              terminalGridParagraph = keptLead ? following.keptLeadParagraph : following.leadGridParagraph;
              terminalCompletes = keptLead && following.keptLeadCompletes === true;
              terminalWholeParagraphHasPlacements = following.wholeParagraphHasPlacements ?? true;
              terminalLeadExtentPt = keptLead ? followingKeptLeadExtentPt! : followingLeadContentExtentPt;
              terminalFreshExtraPt = (keptLead ? freshKeptLeadExtentPt!
                : following.reservedLeadContentExtentPt ?? following.leadContentExtentPt) - terminalLeadExtentPt;
              if (nextBlock.kind === 'paragraph' && (keptLead ? terminalCompletes : following.lineCount === 1)
                && spaceAfterMustFit(nextIndex, nextBlock,
                  following.fullFootnoteReferenceIds?.length ?? 0,
                  keepSetReferenceIds.size > (following.fullFootnoteReferenceIds?.length ?? 0))) {
                const spaceAfterPt = Math.max(0, following.fullExtentPt - terminalLeadExtentPt);
                keepSetExtentPt += spaceAfterPt;
                terminalLeadExtentPt += spaceAfterPt;
                terminalFreshExtraPt = Math.max(0, terminalFreshExtraPt - spaceAfterPt);
              }
              terminalStartsFreshRegion ||= following.startsFreshRegion === true
                || (nextBlock.kind !== 'paragraph' && uprightReleasedHere(sourceKey(nextBlock.source)));
            }
            if (nextBlock.kind !== 'paragraph' || nextBlock.textFrameMember || (continues ? canBeCut(nextBlock, following.lineCount ?? 1) : nextBlock.keepLines)) {
              plainRun = false;
            }
            if (!continues || keepSetBlockedByDeferral) {
              hasTerminalBlock = true;
              break;
            }
            // The existing admission branch below can relocate only a
            // complete keep set that fits a fresh page. The next gap can
            // still consume the preceding space after. Once the rest exceeds
            // the bound, stop re-measuring the shared tail of a long chain.
            if (!atMostWithinLayoutPrecision(
              keepSetExtentPt - previousKeepParagraph.spaceAfterPt, freshPageExtent(state))) {
              runExceedsFreshPage = true;
              break;
            }
          }
          // A table that nothing follows ends the set.
          if (lastMemberIsTable) hasTerminalBlock = true;
          if (endingWithTable && !atMostWithinLayoutPrecision(keepSetExtentPt + footnoteAdmissionForIds(
            [...keepSetReferenceIds], location.availableBounds.widthPt).reservePt, freshPageExtent(state))) {
            keepSetExtentPt = endingWithTable.extentPt;
            terminalLeadExtentPt = endingWithTable.leadExtentPt;
            terminalStartsFreshRegion = endingWithTable.startsFreshRegion;
            terminalFreshExtraPt = 0;
            terminalCompletes = false;
            terminalGridParagraph = undefined;
            terminalUprightEndPt = undefined;
            keepSetReferenceIds.clear();
            endingWithTable.ids.forEach((id) => keepSetReferenceIds.add(id));
            hasTerminalBlock = true;
          }
          const keepSetReservePt = footnoteAdmissionForIds(
            [...keepSetReferenceIds],
            location.availableBounds.widthPt,
          ).reservePt;
          const terminalGridAdmissionPt = terminalGridParagraph
            ? wordGridLineAdmissionExtentPt(terminalGridParagraph,
              terminalWholeParagraphHasPlacements, terminalLeadExtentPt,
              gridLineBodyBottomPt, keepSetReservePt,
              compat.gridEdgeBesideFloatKeepsRelief)
            : terminalLeadExtentPt;
          // A completing kept fragment: the selector's vertical final-line admission.
          const terminalAdmissionPt = terminalCompletes && terminalGridParagraph
            ? wordVerticalRlFinalLineAdmissionExtentPt({
                paragraph: terminalGridParagraph,
                writingMode: region.writingMode,
                logicalLineBoxExtentPt: terminalGridAdmissionPt,
                availableBlockExtentPt: location.availableBounds.heightPt
                  - (keepSetExtentPt - terminalLeadExtentPt),
              })
            : terminalGridAdmissionPt;
          const keepSetAdmissionPt = keepSetExtentPt
            - (terminalLeadExtentPt - terminalAdmissionPt) + keepSetReservePt;
          // `word-vertical-section-upright-block-table`: the table the keep
          // set ends with would reach the band of the notes the keep set
          // and the table refer to, where its placement starts the next
          // page: the same test, so the kept paragraph goes with it.
          if (terminalUprightEndPt !== undefined && !terminalStartsFreshRegion && uprightBoxReachesNotes(
            terminalUprightEndPt, [...keepSetReferenceIds, ...terminalUprightReferenceIds],
            keepSetReservePt, location.availableBounds.widthPt,
          )) terminalStartsFreshRegion = true;
          if (startsFreshPage) laterCutEntryIndex = undefined;
          if (laterCutEntryIndex !== undefined) awaitCut(entryIndex, laterCutEntryIndex);
          const exceedsFreshPage = hasTerminalBlock
            ? !atMostWithinLayoutPrecision(keepSetAdmissionPt + terminalFreshExtraPt, freshPageExtent(state))
            : runExceedsFreshPage;
          // WORD_LONG_KEEP_NEXT_RUN: a run that no page holds starts the next
          // column, and one that starts its column fills it. Its length counts
          // from there, with its own notes where the page holds nothing else.
          const runFillsColumn = plainRun && cursor.boundary === null && startsColumnWithKept(entryIndex)
            && (exceedsFreshPage || !atMostWithinLayoutPrecision(
              location.cursorPt.yPt - state.flow.regionStartBlockPt
                + (region.section.columns.length <= 1 && incomingTailSourceIds.size === 0 ? state.footnoteReservePt : 0)
                + keepSetAdmissionPt + terminalFreshExtraPt,
              freshPageExtent(state)));
          if (
            (hasTerminalBlock || (plainRun && exceedsFreshPage)) && !partsPageStart && laterCutEntryIndex === undefined
            && (!atMostWithinLayoutPrecision(keepSetAdmissionPt, location.availableBounds.heightPt)
              || keepSetBlockedByDeferral
              // `word-vertical-section-upright-block-table`: the table the
              // keep set ends with starts a fresh region from here.
              || terminalStartsFreshRegion)
            && (exceedsFreshPage ? plainRun && !runFillsColumn
              : !runFillsColumn || keepSetBlockedByDeferral || terminalStartsFreshRegion)
          ) {
            keepNextCut = cutsKeptParagraphs && !startsFreshPage
              && !block.keepLines && acquired.fragmentation.kind === 'splittable' && acquired.layout.lines.length > 1;
            if (!keepNextCut) {
              if (cursor.boundary === null) takeDropCapsAlong(entryIndex);
              yield* commitTransition(
                startsFreshPage
                  ? advanceToPage(state.flow, state.flow.section, 'overflow')
                  : advanceColumnOrPage(state.flow, 'overflow'),
                entryIndex,
                true,
              );
              continue;
            }
          }
        }
        const nextEntry = input.sequence[entryIndex + 1];
        const afterNext = input.sequence[entryIndex + 2];
        const isImmediatelyPreBreakAnchor = nextEntry?.kind === 'body-block'
          && nextEntry.block.kind === 'paragraph'
          && afterNext?.kind === 'authored-break'
          && afterNext.break === 'page'
          // A trailing hard break belongs to the anchor's own source paragraph.
          // It governs what follows that paragraph; it is not evidence that the
          // preceding inline resource and anchor form a movable keep group.
          && afterNext.sameSourceParagraphAsPrevious !== true;
        // `word-pre-break-inline-drawing-group`
        const hasInlineDrawingResource = wordPreBreakInlineDrawingResource(acquired.layout);
        if (
          cursor.boundary === null
          && hasInlineDrawingResource
          && isImmediatelyPreBreakAnchor
          && state.flow.pageHasContent
        ) {
          const anchorLocation = locationAfter(location, acquired.blockExtentPt);
          const anchor = session.measureParagraph({
            input: nextEntry.block,
            location: anchorLocation,
            availableInlineExtentPt: anchorLocation.availableBounds.widthPt,
            suppressSpaceBefore: false,
            continuation: Object.freeze({ boundary: null }),
          });
          session.moveAcquisitionCursor(location);
          const anchorExtentPt = wordPreBreakHostAnchorExtentPt(
            anchor.layout,
            anchorLocation.cursorPt.yPt,
          );
          if (anchorExtentPt !== null) {
            const groupExtentPt = acquired.blockExtentPt + anchorExtentPt;
            if (
              !atMostWithinLayoutPrecision(groupExtentPt, location.availableBounds.heightPt)
              && atMostWithinLayoutPrecision(groupExtentPt, freshPageExtent(state))
            ) {
              yield* commitTransition(
                advanceColumnOrPage(state.flow, 'overflow'),
                entryIndex,
              );
              continue;
            }
          }
        }
        const followingEntry = input.sequence[entryIndex + 1];
        const followedByHardPageBreak = followingEntry?.kind === 'authored-break'
          && followingEntry.break === 'page';
        if (
          cursor.boundary === null
          && followedByHardPageBreak
        ) {
          // `word-pre-break-anchor-paragraph`
          const neutral = wordFlowNeutralPreBreakAnchorParagraph(acquired.layout);
          if (neutral !== null) {
            state = acceptPageNode(
              state,
              neutral,
              block.source,
              0,
              fragmentStartKey,
              acceptedOccurrenceIds,
              allocations,
            );
            if (acquired.flowRegistryDelta) {
              session.commitFlowRegistryDelta(acquired.flowRegistryDelta);
            }
            cursor = null;
            session.moveAcquisitionCursor(acquisitionLocation(state));
            continue;
          }
        }
        // WORD_HOST_FLOAT_BOTTOM_MARGIN_DEFERRAL: a host-owned wrapping float
        // whose box would cross the unreserved body bottom rises to end there
        // when it then stays below its anchor line; otherwise its anchor line
        // moves on, and the lines left behind are acquired again without the
        // moved floats. A line that starts its region stays, its crossing
        // floats lose their text wrap, and the page ends after it.
        const movesWholeParagraph = (): boolean => compat.hostAnchorLineDeferral === 'paragraph'
          && cursor!.boundary === null && pageCanGainSpaceByRelocating();
        let hostFloatLineBreak: number | undefined;
        let hostFloatKeptAtRegionStart = false;
        // WORD_HOST_ANCHOR_LINE_DEFERRAL ends the page in the same way.
        const deferredHostAnchors = hostAnchorsDeferredHere(block.source);
        if (deferredHostAnchors.length > 0 && movesWholeParagraph()) {
          hostFloatLineBreak = 0;
        } else if ((hostFloatDeferralRegion || deferredHostAnchors.length > 0) && acquired.hostFloatsByLine) {
          const firstLineMayMove = pageCanGainSpaceByRelocating();
          const initial = acquired;
          const moving = new Set<string>(deferredHostAnchors);
          const stuck = new Set<string>();
          const lifts = new Map<string, number>();
          const reacquire = () => session.measureParagraph(Object.freeze({
            ...acquisitionRequest,
            deferredHostAnchorKeys: Object.freeze([...moving, ...stuck].sort()),
            hostAnchorLiftsPt: Object.freeze([...lifts].sort(([left], [right]) => left.localeCompare(right))),
          }));
          if (moving.size > 0) acquired = reacquire();
          // Each step defers, fixes or lifts at least one more float; the
          // bound only guards against a wrap that keeps re-crossing.
          for (let attempt = 0; attempt < HOST_FLOAT_PLAN_ATTEMPTS; attempt += 1) {
            const anchored = moving.size === 0 ? undefined : anchorLineIndexOf(acquired.layout, moving);
            if (moving.size > 0 && anchored === undefined) {
              // The moved floats left this acquisition: nothing is deferred.
              acquired = initial;
              moving.clear(); stuck.clear(); lifts.clear();
              hostFloatLineBreak = undefined;
              break;
            }
            if (anchored === 0 && !firstLineMayMove) {
              // Without the moved floats their anchors start the region.
              moving.forEach((key) => stuck.add(key));
              moving.clear();
              acquired = reacquire();
              continue;
            }
            const plan: HostFloatBottomMarginPlan = hostFloatDeferralRegion && acquired.hostFloatsByLine
              ? hostFloatBottomMarginPlan(acquired.hostFloatsByLine, unreservedBodyBottomPt!, anchored)
              : Object.freeze({ lifts: Object.freeze([]) });
            let changed = false;
            const lift = (entries: HostFloatBottomMarginPlan['lifts']): void => entries.forEach(([key, liftPt]) => {
              lifts.set(key, (lifts.get(key) ?? 0) + liftPt);
              changed = true;
            });
            lift(plan.lifts);
            hostFloatLineBreak = anchored;
            if (plan.line?.index === 0 && firstLineMayMove) {
              hostFloatLineBreak = 0;
              break;
            }
            if (plan.line?.index === 0) {
              plan.line.fixedKeys.forEach((key) => stuck.add(key));
              lift(plan.line.lifts);
              changed = true;
            } else if (plan.line) {
              plan.line.keys.forEach((key) => moving.add(key));
              changed = true;
            }
            if (!changed) break;
            acquired = reacquire();
          }
          hostFloatKeptAtRegionStart = stuck.size > 0;
          if (stuck.size > 0 && acquired.layout.lines.length > 1) {
            hostFloatLineBreak = Math.min(hostFloatLineBreak ?? 1, 1);
          }
          // At the step bound the last index may name a line that the final
          // acquisition no longer has.
          if (hostFloatLineBreak !== undefined && hostFloatLineBreak >= acquired.layout.lines.length) {
            hostFloatLineBreak = undefined;
          }
        }
        const fragmentCursor = cursor;
        // Selects the fragment of one acquisition of this paragraph that
        // fits here, with the footnote plans charged while selecting it.
        const selectFragment = (measured: AcquiredParagraphBlock, lineLimit?: number) => {
          // WORD_SECTION_MARK_BLANK_PAGE_SUPPRESSION.
          // WORD_CONTINUOUS_SECTION_MARK_SPACING: a mark that keeps its line
          // before a continuous section does not leave a full page either.
          const markStaysOnPage = followingEntry?.kind === 'begin-section'
            && (startsOnNewPage(followingEntry.section.startType)
              || (followingEntry.section.startType === 'continuous' && !compat.sectionEndKeepsEmptyParagraph));
          // The empty-mark allowance can apply only to an undecorated inkless
          // mark that starts here, without keepNext unless it ends a section
          // on this page; any other fragment ignores
          // the reserve, so its whole-note acquisition is not performed (it
          // would otherwise touch every note of a long paragraph per attempt).
          const markReserveMatters = fragmentCursor.boundary === null && block.inkless === true
            && (!block.keepNext || markStaysOnPage) && isUndecoratedInklessMark(measured.layout);
          const markReservePt = markReserveMatters
            ? footnoteAdmission(measured.layout, location.availableBounds.widthPt).reservePt
            : 0;
          const pageBottomIsUnreserved = (reserves[state.flow.pageIndex]?.bottom ?? 0) === 0
            && state.footnoteReservePt === 0;
          const physicalRegionBottomIsActive = activeBlockEndPt(state) === activeRegion(state).blockEndPt;
          // Compatibility-owned physical-edge empty-mark admission.
          const trailingMarkAdmissionAllowancePt =
            wordTrailingEmptyMarkAdmissionAllowancePt({
              hasContinuationBoundary: fragmentCursor.boundary !== null,
              inkless: block.inkless === true,
              undecorated: isUndecoratedInklessMark(measured.layout),
              keepNext: block.keepNext,
              markReservePt,
              pageBottomIsUnreserved,
              // No footnote in any column of the page: the active reserve
              // alone misses a note held by another column's band.
              pageBottomIsFootnoteFree: state.footnoteReservePt === 0
                && ![...(columnBandReservesByPage.get(state.flow.pageIndex)?.values() ?? [])]
                  .some((reservePt) => reservePt > 0),
              physicalRegionBottomIsActive,
              markStaysOnPage,
              markExtentPt: measured.blockExtentPt,
              markOnLineGrid: measured.markOnLineGrid === true,
              markMultipleLeadingPt: measured.markMultipleLeadingPt ?? 0,
              markGridAfterLeadingPt: measured.markGridAfterLeadingPt,
            });
          // A proven anchor-line deferral ends this page just above that line.
          const provenAnchorLineBreak = deferredAnchorLineIndex(measured.layout);
          const lineBreaks = [provenAnchorLineBreak, hostFloatLineBreak, lineLimit]
            .filter((index) => index !== undefined);
          const anchorLineBreak = lineBreaks.length === 0 ? undefined : Math.min(...lineBreaks);
          // Same fresh-region rule as framed paragraphs: a page whose band
          // holds carried note lines is not fresh (pageCanGainSpaceByRelocating).
          // WORD_COVERED_COLUMN_LINE: so does a column whose first line
          // drawings moved down.
          const firstLine = measured.layout.lines[0];
          const canRelocateParagraph = pageCanGainSpaceByRelocating()
            || (compat.textLeavesCoveredColumn && location.opensPageColumn === true && !inLastColumn(state)
              && firstLine !== undefined
              && firstLine.bounds.yPt > location.cursorPt.yPt + measured.layout.spacing.beforePt + FLOAT_OVERLAP_EPS);
          // Continuation mode (the public default) reserves each referenced note
          // at its reference line; later lines are admitted only beside those
          // committed plans. With continuation off every note stays whole.
          const notePlans = services.allowFootnoteContinuation === true
            ? referenceLineFootnotePlans(measured.layout, {
                canRelocate: canRelocateParagraph,
                indivisible: measured.fragmentation.kind === 'indivisible',
                continuesFromPrevious: fragmentCursor.boundary !== null,
                entryIndex,
                keepLines: block.keepLines && (fragmentCursor.boundary === null
                  || (fragmentCursor.resumedAfterDeferredNote === true && canRelocateParagraph)),
                widowControl: block.widowControl,
                lineEndLimit: anchorLineBreak,
                admissionLimitPt: location.availableBounds.heightPt + trailingMarkAdmissionAllowancePt,
                authoredSpaceAfterPt: block.spaceAfterPt,
                writingMode: activeRegion(state).writingMode,
              })
            : null;
          const selected = selectParagraphFragment(
            measured.layout,
            fragmentCursor,
            measured.fragmentation,
            location.availableBounds.heightPt + trailingMarkAdmissionAllowancePt,
            freshPageExtent(state),
            canRelocateParagraph,
            {
              keepLines: block.keepLines,
                widowControl: block.widowControl,
                authoredSpaceAfterPt: spaceAfterMustFit(
                  entryIndex, block, footnoteIdsInRetainedSlice(measured.layout).length, false, measured.layout.lines)
                  ? 0 : block.spaceAfterPt,
                ...(gridLineBodyBottomPt === undefined ? {} : { unreservedBodyBottomPt: gridLineBodyBottomPt }),
                ...(noteFreeBodyBottom ? { noteFreeBodyBottom } : {}),
                writingMode: activeRegion(state).writingMode,
              ...(anchorLineBreak === undefined ? {} : { lineEndLimit: anchorLineBreak }),
              besideFloatKeepsGridRelief: compat.gridEdgeBesideFloatKeepsRelief,
            },
            (fragment) => notePlans
              ? notePlans.reservePt(fragment.lines.length)
              : footnoteAdmission(fragment, location.availableBounds.widthPt).reservePt,
            (reservePt) => !footnoteReserveInvadesCommittedPageContent(reservePt),
          );
          return {
            selected: notePlans?.movesKeptLines ? {
              fragment: null, nextCursor: fragmentCursor, requiresFreshFlowRegion: true,
              additionalReservePt: 0, admittedBlockExtentPt: 0, admissionExtentPt: 0,
            } : selected,
            notePlans,
          };
        };
        let { selected, notePlans } = selectFragment(acquired);
        if (compat.hostAnchorLineDeferral === 'paragraph' && defersHostAnchors() && acquired.hostFloatsByLine
          && (selected.nextCursor || selected.requiresFreshFlowRegion)) {
          // WORD_HOST_ANCHOR_LINE_DEFERRAL within one paragraph: the lines of
          // this page do not wrap around a drawing anchored in a later line.
          // Where its anchor line fits only without it, the paragraph moves.
          const later = new Set(acquired.hostFloatsByLine.slice(selected.fragment?.lines.length ?? 0).flat()
            .map(({ key }) => key));
          const unwrapped = later.size === 0 ? null : session.measureParagraph(Object.freeze({
            ...acquisitionRequest, deferredHostAnchorKeys: Object.freeze([...later].sort()),
          }));
          const anchorLine = unwrapped ? anchorLineIndexOf(unwrapped.layout, later) : undefined;
          if (unwrapped && anchorLine) {
            const choice = selectFragment(unwrapped);
            const pushesItself = (choice.selected.fragment?.lines.length ?? 0) > anchorLine;
            acquired = unwrapped;
            ({ selected, notePlans } = !pushesItself ? choice
              : selectFragment(unwrapped, movesWholeParagraph() ? 0 : anchorLine));
          }
        }
        if (keepNextCut && selected.fragment && selected.nextCursor === null) {
          // All of it fits, but not what it is kept with.
          if (compat.keepNextSplit === 'last-lines') {
            ({ selected, notePlans } = selectFragment(acquired, acquired.layout.lines.length - 1));
          } else {
            if (cursor.boundary === null) takeDropCapsAlong(entryIndex);
            yield* commitTransition(advanceColumnOrPage(state.flow, 'overflow'), entryIndex, true);
            continue;
          }
        }
        // `word-vertical-section-upright-table-rewrapped-strip`: the line
        // strip before an upright block table of a vertical section wraps
        // around the table, and the table stays at the block position the
        // flow reaches when that strip is laid out without it. So a fragment
        // that ends its paragraph just before such a table is laid out
        // twice: once as selected above, which gives that block position and
        // with it the tables placed there, and once around those tables. The
        // second layout is kept when it still ends the paragraph in this
        // region; its overflow fills the following strips beside the tables
        // and the flow continues after it, while the tables take the planned
        // slots when the flow reaches them. Otherwise the tables keep their
        // place all the same and the paragraph is paginated beside them like
        // any other paragraph beside an exclusion (the rule records the
        // control). Each fragment is tried once and no table placed earlier
        // moves.
        let uprightBlocks: UprightBlockRegistration | null = null;
        let uprightBlocksFor = '';
        let uprightBlocksIndex = -1;
        const entryAfter = input.sequence[entryIndex + 1];
        const tableAfter = entryAfter?.kind === 'adjacent-table-group' ? entryAfter
          : entryAfter?.kind === 'body-block' && entryAfter.block.kind === 'table' ? entryAfter.block : null;
        if (
          session.planUprightBlocks
          && selected.fragment && selected.nextCursor === null && !selected.requiresFreshFlowRegion
          && tableAfter !== null
          && activeRegion(state).writingMode !== 'horizontal-tb'
          // The host float deferral above decided this acquisition without
          // the tables; a paragraph it moved a float or a line of is not
          // laid out again around them.
          && hostFloatLineBreak === undefined && !hostFloatKeptAtRegionStart
          && !uprightReleasedHere(sourceKey(tableAfter.source))
        ) {
          const unwrappedChargePt = Math.min(selected.admittedBlockExtentPt, location.availableBounds.heightPt);
          const unwrappedReservePt = notePlans
            ? notePlans.reservePt(selected.fragment.lines.length)
            : footnoteAdmission(selected.fragment, location.availableBounds.widthPt).reservePt;
          // Where the flow reaches the table after this fragment and its notes.
          const reached = locationAfter(location, unwrappedChargePt);
          const tableLocation = Object.freeze({
            ...reached,
            availableBounds: Object.freeze({
              ...reached.availableBounds,
              heightPt: Math.max(0, reached.availableBounds.heightPt - unwrappedReservePt),
            }),
          });
          // The wrapped drawings this fragment anchors are committed with it,
          // after the plan: the plan meets them where the fragment laid out
          // without the tables has them.
          const precedingDrawings = uprightPrecedingDrawings(
            acquired.flowRegistryDelta?.floats?.entries, selected.fragment,
          );
          const madePlan = session.planUprightBlocks({
            input: tableAfter,
            location: tableLocation,
            ...(precedingDrawings.length > 0 ? { precedingDrawings } : {}),
            availableInlineExtentPt: tableLocation.availableBounds.widthPt,
            availableBlockExtentPt: tableLocation.availableBounds.heightPt,
            freshPageBlockExtentPt: freshPageExtent(state),
            pageHasContent: true,
            lastColumnOfPage: inLastColumn(state),
          });
          // A plan whose box would reach the band of the notes this fragment
          // and the planned tables refer to is not made: a planned table
          // cannot move afterwards. The tables are then placed when the flow
          // reaches them, where they start the next page
          // (committedFootnoteContentEndPt).
          const planned = madePlan?.box && uprightBoxReachesNotes(
            madePlan.box.yPt + madePlan.box.heightPt,
            [...footnoteIdsInRetainedSlice(selected.fragment), ...(madePlan.footnoteReferenceIds ?? [])],
            unwrappedReservePt,
            location.availableBounds.widthPt,
          ) ? null : madePlan;
          if (planned) {
            // Wrapping the fragment around the planned tables can move a
            // drawing positioned relative to its character or line. The
            // tables do not follow it: the fragment is laid out with its
            // drawings below the planned box, as below a table in place
            // (AnchorReflowMoves), so the planning is one plan and one
            // layout however the drawings move. The plan is accepted only
            // when the drawings of that fragment, the one committed, leave
            // its box clear. One that does not (a drawing the paragraph's
            // acquisition does not place) drops the plan: the fragment is
            // committed as laid out without the tables, and each table
            // meets its drawings on the page when the flow reaches it.
            const wrapped = session.measureParagraph({ ...acquisitionRequest, besideUprightBlocks: planned });
            const wrappedChoice = wrapped.placement ? null : selectFragment(wrapped);
            if (wrappedChoice?.selected.fragment && wrappedChoice.selected.nextCursor === null
              && !wrappedChoice.selected.requiresFreshFlowRegion) {
              const plannedBox = uprightRegistrationTableBox(planned)?.box;
              const coversPlan = plannedBox !== undefined && uprightDrawingFrames(
                wrapped.flowRegistryDelta?.floats?.entries, wrappedChoice.selected.fragment,
              ).some((frame) => uprightRectsShareArea(frame, plannedBox));
              if (!coversPlan) {
                acquired = wrapped;
                ({ selected, notePlans } = wrappedChoice);
                uprightBlocks = planned;
                uprightBlocksFor = sourceKey(tableAfter.source);
                uprightBlocksIndex = tableAfter.source.path[0]!;
              }
            } else if (canRecoverOnPage) {
              // The paragraph no longer ends here beside the tables: it is
              // paginated again as any paragraph beside an exclusion (its
              // lines move to the next column or page as they must), and the
              // tables keep their place; its drawings lie below them.
              // The flow can reach them in another column. They are not
              // page pins yet: a table raised over an earlier column still
              // asks for one when the flow reaches it.
              retainUprightPlan(sourceKey(tableAfter.source), tableAfter.source.path[0]!, planned);
              session.commitUprightBlocks?.(Object.freeze({
                ...planned,
                slots: Object.freeze(planned.slots.map((slot) => Object.freeze({ ...slot, anyColumn: true }))),
              }));
              session.moveAcquisitionCursor(location);
              continue;
            }
          }
          session.moveAcquisitionCursor(location);
        }
        if (selected.requiresFreshFlowRegion) {
          if (cursor.boundary === null) takeDropCapsAlong(entryIndex);
          yield* commitTransition(
            advanceColumnOrPage(state.flow, 'overflow'),
            entryIndex,
            true,
          );
          continue;
        }
        if (!selected.fragment) throw new Error('Paragraph acquisition made no progress');
        if (acquired.uprightDrawingPins && canRecoverOnPage && !uprightPinsDroppedHere()) {
          // `word-vertical-section-upright-block-table`: the drawings of
          // this fragment that were registered when the page started, with
          // the geometry the fragment gives them (uprightDrawingPins above).
          const accepted = new Set(selected.fragment.drawings.flatMap((drawing) => {
            const occurrenceId = drawing.anchorLayer?.acquisitionOccurrenceId ?? drawing.anchorLayer?.occurrenceId;
            return occurrenceId === undefined ? [] : [occurrenceId];
          }));
          uprightPinsOf(state.flow.pageIndex);
          for (const found of acquired.uprightDrawingPins) {
            if (!accepted.has(found.occurrenceId) || uprightDrawingPins.has(found.occurrenceId)) continue;
            foundDrawingPins.set(found.occurrenceId, found.pin);
            if (found.differs) drawingReplayPending = true;
          }
        }
        // Commit exactly the plan objects charged during selection, taken
        // against the pre-acceptance page state; plans of rejected later
        // reference lines are never committed.
        const plannedNotes = notePlans?.admissionThrough(selected.fragment.lines.length);
        let fragment = selected.fragment;
        // The final line carries any deleted note shapes. Its own admitted
        // notes shorten their margin frame just like notes reserved earlier.
        if (selected.nextCursor === null && selected.additionalReservePt > 0 && acquired.layoutWithCarriedNoteMarginBottom) {
          const layout = acquired.layoutWithCarriedNoteMarginBottom(
            location.availableBounds.yPt + location.availableBounds.heightPt - selected.additionalReservePt,
          );
          fragment = fragment.continuation
            ? sliceParagraphLayout(layout, fragment.continuation, fragment.id)
            : layout;
        }
        if (pendingFrameRun && cursor.boundary === null) {
          const at = acquisitionLocation(state);
          frameAnchorObservations.push(Object.freeze({
            ...pendingFrameRun,
            anchorPageIndex: at.pageIndex,
            anchorFlowDomainId: at.flowDomainId,
          }));
          pendingFrameRun = null;
        }
        const chargePt = Math.min(selected.admittedBlockExtentPt, location.availableBounds.heightPt);
        const retainedSpaceAfterPt = regionRetainedSpaceAfterPt(selected.fragment, chargePt);
        cutSpaceAfterPt = selected.fragment.spacing.afterPt - retainedSpaceAfterPt;
        state = acceptPageNode(
          state,
          fragment,
          block.source,
          chargePt,
          fragmentStartKey,
          acceptedOccurrenceIds,
          allocations,
          acquired.placement,
          retainedSpaceAfterPt,
        );
        let notes = plannedNotes
          ?? footnoteAdmission(selected.fragment, location.availableBounds.widthPt);
        // Like a zero-charge row, a line on a covered page keeps its reference
        // but leaves the entire note to the queue before the next body entry.
        const noteAlone = notes.ids.length > 0 && !noteController
          && state.flow.pageContentEndBlockPt <= state.flow.pageContentStartBlockPt;
        // So does a line that the page keeps while a note before its own
        // waits for the next page.
        if (noteAlone || (notes.reservePt === Number.MAX_VALUE && !noteController && recoveryAllowed('footnote', notes.ids))) {
          notes = deferredFootnotes(notes.ids);
        }
        assertAdmission(notes.ids, notes.reservePt, selected.admissionExtentPt + notes.reservePt);
        commitFootnotes(notes.ids, notes.layouts, notes.continuations);
        if (acquired.flowRegistryDelta) {
          const acceptedDelta = paragraphFlowRegistryDeltaForAcceptedFragment(
            acquired.flowRegistryDelta,
            selected.fragment,
          );
          if (acceptedDelta) session.commitFlowRegistryDelta(acceptedDelta);
        }
        if (uprightBlocks) {
          session.commitUprightBlocks?.(uprightBlocks);
          retainUprightPlan(uprightBlocksFor, uprightBlocksIndex, uprightBlocks);
        }
        cursor = selected.nextCursor;
        if (awaitedCut && (cursor || entryIndex >= awaitedCut.cutEntryIndex)) awaitedCut = null;
        hostFloatRegionEndsAfterParagraph = hostFloatKeptAtRegionStart && cursor === null;
        if (noteAlone) {
          if (cursor) cursor = Object.freeze({ ...cursor, resumedAfterDeferredNote: true });
          // Draining already advances the flow. Let paragraph selection use
          // any space left above the note before advancing again.
          yield* drainPendingFootnotes(entryIndex);
        } else if (cursor) {
          yield* commitTransition(
            hostFloatKeptAtRegionStart
              ? advanceToPage(state.flow, state.flow.section, 'overflow')
              : advanceColumnOrPage(state.flow, 'overflow'),
            entryIndex,
          );
        }
        location = acquisitionLocation(state);
        session.moveAcquisitionCursor(location);
      }
      if (!block.textFrameMember) {
        previousParagraph = cutSpaceAfterPt > 0
          ? Object.freeze({ ...block, spaceAfterPt: Math.max(0, block.spaceAfterPt - cutSpaceAfterPt), cutSpaceAfterPt })
          : block;
      }
      if (hostFloatRegionEndsAfterParagraph) {
        let nextIndex = entryIndex + 1;
        while (input.sequence[nextIndex]?.kind === 'consume-source') nextIndex += 1;
        const next = input.sequence[nextIndex];
        if (next?.kind === 'authored-break' || next?.kind === 'begin-section') breakLineDeclinedEntryIndex = nextIndex;
        if ((next?.kind === 'begin-section'
          && (next.section.startType === 'continuous' || next.section.startType === 'nextColumn'))
          || (next?.kind === 'authored-break' && next.break === 'column')) {
          // Let the boundary open the next page in a single transition.
          keptHostFloatEndsPage = true;
        } else if (next?.kind === 'body-block' || next?.kind === 'adjacent-table-group') {
          yield* commitTransition(advanceToPage(state.flow, state.flow.section, 'overflow'), entryIndex + 1);
        }
      }
    } else {
      previousParagraph = null;
      // Only a paragraph anchors a frame run (ECMA-376 §17.3.1.11).
      pendingFrameRun = null;
      currentEntryResume = () => ({ kind: 'table', entryIndex, cursor: undefined });
      if (block.kind === 'table' && resumed?.kind !== 'table') {
        const tableKey = `table:${sourceKey(block.source)}`;
        const minimumPage = minimumTablePageBySource?.get(tableKey);
        if ((block.pageOwnedFloatingTable === true && !placedTables.has(sourceKey(block.source))) || minimumPage !== undefined) {
          recordAnchorInput(Object.freeze({
            kind: 'page-owned-table',
            pageIndex: state.flow.pageIndex,
            key: tableKey,
            floor: minimumPage,
          }));
        }
        if (minimumPage !== undefined) {
          // §17.4.57 gives the page-owned table a fixed position and a minimum
          // distance from adjacent text. Word controls show that a table whose
          // own exclusion sends its preceding text past candidate page p is
          // instead tried on p+1. Do not jump to the observed source page:
          // intermediate pages may still admit the table. This floor belongs
          // only to this exact convergence run.
          while (state.flow.pageIndex < minimumPage) {
            yield* commitTransition(
              advanceToPage(state.flow, state.flow.section, 'overflow'),
              entryIndex,
            );
          }
        }
      }
      // `word-vertical-section-upright-block-table`: a table released on this
      // page starts the next one (settleUprightPinsBeforePageClose).
      if (resumed?.kind !== 'table' && state.flow.pageHasContent && uprightReleasedHere(sourceKey(block.source))) {
        yield* commitTransition(
          advanceToPage(state.flow, state.flow.section, 'overflow'),
          entryIndex,
        );
      }
      // `word-page-table-page-registration`: a released table.
      if (resumed?.kind !== 'table' && pageTables.page === state.flow.pageIndex
        && pageTables.released === sourceKey(block.source)) {
        yield* commitTransition(advanceToPage(state.flow, state.flow.section, 'overflow'), entryIndex);
      }
      // A text-anchored table whose moved lines left it no room starts the
      // next column (releaseLastTextTable).
      if (resumed?.kind !== 'table' && textTables.page === state.flow.pageIndex
        && textTables.released.has(releaseKey(sourceKey(block.source), acquisitionLocation(state).flowDomainId))) {
        yield* commitTransition(advanceColumnOrPage(state.flow, 'overflow'), entryIndex);
      }
      let cursor: BodyTableContinuationCursor | undefined = resumed?.kind === 'table' ? resumed.cursor : undefined;
      const tableResume = (): PageEntryResume => ({ kind: 'table', entryIndex, cursor });
      currentEntryResume = tableResume;
      // An owner segment pending at the end of a region starts the next one
      // as a fresh region (table-owner-runs.ts): every transition that leaves
      // the region with a same-region entry pending passes through here.
      const enteringFreshRegion = (
        next: BodyTableContinuationCursor | undefined,
      ): BodyTableContinuationCursor | undefined => next?.ownerSegmentEntry === 'same-region'
        ? Object.freeze({ ...next, ownerSegmentEntry: 'fresh-region' as const })
        : next;
      // The source block before the table, past consumed-source entries: a
      // keepNext paragraph there is kept with it (WORD_VERTICAL_UPRIGHT_TABLE_ROW_FIT).
      let previousIndex = entryIndex - 1;
      while (previousIndex >= 0 && input.sequence[previousIndex]!.kind === 'consume-source') previousIndex -= 1;
      const previousEntry = previousIndex >= 0 ? input.sequence[previousIndex] : undefined;
      const followsKeepWithNext = previousEntry?.kind === 'body-block'
        && previousEntry.block.kind === 'paragraph'
        && previousEntry.block.keepNext === true;
      let complete = false;
      // The balance cuts the flow. A floating table takes no place in it, so
      // the end of the page cuts it, not that of the balanced column.
      let passesBalance = false;
      let unwrappedLocation: BodyAcquisitionLocation | undefined;
      // WORD_BODY_TABLE_AT_STORY_TABLE: how the fragment `key` is being fitted
      // to the page's header and footer tables, and where it was first tried.
      let storyTableFit: Readonly<{
        key: string; fit?: 'above' | 'below' | 'over'; startPt: number; belowPt: number;
      }> | undefined;
      const fitToStoryTables = (fit: 'above' | 'below' | 'over') => {
        if (!storyTableFit) return;
        const belowPt = storyTableFit.fit === undefined ? state.flow.cursorBlockPt : storyTableFit.belowPt;
        storyTableFit = { ...storyTableFit, fit, belowPt };
        state = Object.freeze({
          ...state,
          flow: Object.freeze({ ...state.flow, cursorBlockPt: fit === 'below' ? belowPt : storyTableFit.startPt }),
        });
        session.moveAcquisitionCursor(acquisitionLocation(state));
      };
      // The page and fragment whose notes keep the page-end clip (below).
      let notesKeepClipAt: string | undefined;
      // The last accepted fragment is a whole row placed past a
      // story-narrowed band (WORD_STORY_NARROWED_BAND_ROW_FIRST_UNIT).
      let rowEndsPhysicalPage = false;
      while (!complete) {
        const fragmentStartKey = tableFragmentStartKey(cursor);
        const location = acquisitionLocation(passesBalance ? setBodyBalanceTarget(state, null) : state);
        // WORD_STORY_NARROWED_BAND_ROW_FIRST_UNIT (measured before mode 15
        // only): only a fragment that starts a physical page, in its first
        // column, whose own stories narrow its band (storyNarrowedPageStart).
        // On a page that holds footnotes, or for a fragment that admits some
        // (below), the row keeps the ordinary page-end clip.
        const narrowedBandKey = `${state.flow.pageIndex}:${fragmentStartKey}`;
        let atStoryNarrowedPageStart = compat.storyNarrowedBandRowFirstUnit && storyNarrowedPageStart(state);
        const storyNarrowedBodyInterval = (): boolean => atStoryNarrowedPageStart
          && state.footnoteReservePt <= 0
          && notesKeepClipAt !== narrowedBandKey;
        if (!unwrappedLocation || unwrappedLocation.flowDomainId !== location.flowDomainId
          || unwrappedLocation.pageIndex !== location.pageIndex
          || unwrappedLocation.columnIndex !== location.columnIndex) {
          unwrappedLocation = location;
        }
        const initialLocation = unwrappedLocation;
        const emptyBodyInterval = state.flow.pageContentEndBlockPt <= state.flow.pageContentStartBlockPt;
        const pageStoryTableIds = openedStoryTables.get(state.flow.pageIndex)?.map(({ id }) => id);
        const storyTableKey = `${location.flowDomainId}:${fragmentStartKey}`;
        const fittedToStoryTables = storyTableFit?.key === storyTableKey ? storyTableFit : undefined;
        const startsFullRegion = state.flow.cursorBlockPt <= state.flow.regionStartBlockPt + 1e-6
          && activeBlockEndPt(state) - state.flow.cursorBlockPt + 1e-6 >= freshPageExtent(state);
        const nextBlockStartsBelow = (table: AcquiredTableBlock): boolean => {
          const tableIds = footnoteIdsInRetainedSlice(table.layout);
          const reserveOf = (ids: readonly string[] = []) => footnoteAdmissionForIds(
            [...new Set([...tableIds, ...ids])], location.availableBounds.widthPt).reservePt;
          const keptIds: string[] = [];
          let keptPt = 0;
          let previous: BodyParagraphSourceInput | null = null;
          for (let at = entryIndex + 1; ; at += 1) {
            while (input.sequence[at]?.kind === 'consume-source') at += 1;
            const entry = input.sequence[at];
            if (entry?.kind !== 'body-block' && entry?.kind !== 'adjacent-table-group') return true;
            const next = entry.kind === 'body-block' ? entry.block : entry;
            if (next.kind === 'paragraph' && (next.pageBreakBefore || next.sectionMarkRole === 'collapse-mark')) return true;
            const gap = previous && next.kind === 'paragraph' ? paragraphGapAdjustment(
              previous, next, previous.spaceAfterPt, next.spaceBeforePt, paragraphGapFoldOf(compat)) : null;
            keptPt -= gap?.overlap ?? 0;
            const below = locationAfter(location, table.blockExtentPt + keptPt);
            const following = session.measureFollowingBlock({
              input: next,
              location: below,
              availableInlineExtentPt: below.availableBounds.widthPt,
              ...(gap?.suppressBefore ? { suppressSpaceBefore: true } : {}),
              freshPageBlockExtentPt: freshPageExtent(state),
              lastColumnOfPage: inLastColumn(state),
              ...(next.kind !== 'paragraph' && tableIds.length + keptIds.length > 0
                ? { precedingFootnoteReservePt: reserveOf(keptIds) } : {}),
            });
            const leadIds = (following.keptLeadExtentPt === undefined
              ? following.leadFootnoteReferenceIds : following.keptLeadFootnoteReferenceIds) ?? [];
            const leadPt = following.keptLeadExtentPt ?? following.leadContentExtentPt;
            const afterPt = next.kind === 'paragraph'
              && (following.keptLeadExtentPt === undefined ? following.lineCount === 1 : following.keptLeadCompletes === true)
              && spaceAfterMustFit(at, next, leadIds.length, tableIds.length + keptIds.length > 0)
              ? Math.max(0, following.fullExtentPt - leadPt) : 0;
            const chargePt = table.blockExtentPt + keptPt + leadPt + afterPt + reserveOf([...keptIds, ...leadIds]);
            // A paragraph kept with a later one takes the table with it
            // (WORD_KEEP_NEXT_ROW), unless no page holds them all.
            if (previous && !atMostWithinLayoutPrecision(chargePt, freshPageExtent(state))) return true;
            if (following.startsFreshRegion || !atMostWithinLayoutPrecision(chargePt, location.availableBounds.heightPt)) return false;
            if (next.kind !== 'paragraph' || !next.keepNext || next.textFrameMember || compat.keepNextSplit === 'none'
              || activeRegion(state).writingMode !== 'horizontal-tb' || canBeCut(next, following.lineCount ?? 1)) return true;
            keptPt += following.fullExtentPt;
            keptIds.push(...following.fullFootnoteReferenceIds ?? []);
            previous = next;
          }
        };
        const measureAt = (
          availableBlockExtentPt: number,
          freshPageBlockExtentPt: number,
          breakBeforeRowIndex?: number,
        ) => session.measureTable({
            input: block,
            location,
            unwrappedLocation: initialLocation,
            availableInlineExtentPt: location.availableBounds.widthPt,
            availableBlockExtentPt,
            // The room below a story table is the same on every page. A row
            // that such a table moved is not cut for the rest of this one.
            freshPageBlockExtentPt: !fittedToStoryTables ? freshPageBlockExtentPt
              : fittedToStoryTables.fit === 'below' ? availableBlockExtentPt : freshPageExtent(state),
            pageHasContent: state.flow.pageHasContent,
            // The page's own interval, not the fresh page's: a later page's
            // reserve may not be measured yet in this reserve pass.
            ...(emptyBodyInterval
              ? { emptyBodyInterval: true as const }
              : atStoryNarrowedPageStart
                ? { storyNarrowedPageStart: storyNarrowedBodyInterval() ? 'whole-row' as const : 'clipped' as const }
                : fittedToStoryTables?.fit === 'below' ? { storyNarrowedPageStart: 'whole-row' as const } : {}),
            ...(pageStoryTableIds ? { pageStoryTables: {
              ids: pageStoryTableIds,
              ...(fittedToStoryTables?.fit ? { fit: fittedToStoryTables.fit } : {}),
            } } : {}),
            ...(followsKeepWithNext ? { followsKeepWithNext } : {}),
            ...(startsFullRegion ? { startsFullRegion } : {}),
            lastColumnOfPage: inLastColumn(state),
            flowRegionStartBlockPt: state.flow.regionStartBlockPt,
            ...(pageHasSeveralColumns(state) ? { multiColumnPage: true as const } : {}),
            ...(state.footnoteReservePt > 0 ? { footnoteReservePage: true as const } : {}),
            ...(cursor ? { cursor } : {}),
            ...(breakBeforeRowIndex === undefined ? {} : { breakBeforeRowIndex }),
          });
        const requestAt = (availableBlockExtentPt: number, freshPageBlockExtentPt = freshPageExtent(state)): AcquiredTableBlock => {
          const acquired = measureAt(availableBlockExtentPt, freshPageBlockExtentPt);
          const start = acquired.keptRowsStartIndex;
          // WORD_KEEP_NEXT_ROW: the last rows go to the next page with a block that starts there.
          if (start === undefined || (start === 0 && (!state.flow.pageHasContent || followsKeepWithNext || startsFullRegion))
            || nextBlockStartsBelow(acquired)) return acquired;
          return start > 0 ? measureAt(availableBlockExtentPt, freshPageBlockExtentPt, start)
            : Object.freeze({ layout: acquired.layout, blockExtentPt: 0, nextCursor: null, requiresFreshFlowRegion: true });
        };
        let availableBlockExtentPt = location.availableBounds.heightPt;
        let acquired = !state.flow.pageHasContent && noteController?.cutsFirstRow && availableBlockExtentPt > 0
          ? requestAt(availableBlockExtentPt, Math.min(availableBlockExtentPt, freshPageExtent(state)))
          : requestAt(availableBlockExtentPt);
        if (!passesBalance && !cursor && acquired.nextCursor != null && block.kind === 'table'
          && block.textAnchoredFloatingTable && activeBlockEndPt(state) < activeRegion(state).blockEndPt) {
          passesBalance = true;
          continue;
        }
        // The reserve-free first pass opens every page with the band of its
        // margins. A page whose stories will narrow it is recognised there
        // only where that band cannot place the fragment either (a row whose
        // track exceeds it, which no pass could admit, kept whole or clipped
        // at the band end): the page's stories are then measured, and the
        // rule applies as it will on the page.
        if (!atStoryNarrowedPageStart && compat.storyNarrowedBandRowFirstUnit && reserves.length === 0
          && !acquired.requiresFreshFlowRegion
          && (acquired.clipsAuthoredTrack === true || (acquired.layout.clipBounds === undefined
            && acquired.blockExtentPt > availableBlockExtentPt + 1e-6))
          && pageStartInFirstColumn(state) && storyNarrowedWhenMeasured()) {
          atStoryNarrowedPageStart = true;
          acquired = requestAt(availableBlockExtentPt);
        }
        if (acquired.uprightPagePin && canRecoverOnPage) {
          // `word-vertical-section-upright-block-table`: the table lies over
          // a column laid out before its own, or over a drawing registered
          // when the page's layout started. Pin it; the page is laid out
          // again when it closes, with every pin this layout of it found.
          const tableKey = sourceKey(block.source);
          const pinKey = uprightPinKey(tableKey, fragmentStartKey);
          const pagePins = uprightPinsOf(state.flow.pageIndex);
          if (!uprightPinnedOnce.has(pinKey) && !uprightReleasedHere(tableKey) && !uprightPinsDroppedHere()) {
            uprightPinnedOnce.add(pinKey);
            pagePins.set(pinKey, {
              tableKey, sourceIndex: block.source.path[0]!, registration: acquired.uprightPagePin, consumed: false,
            });
            uprightReplayPending = true;
          }
        }
        // A prior pass may know only a larger future-page header band. Once
        // recovery is authorised, this already opened fresh band's measured
        // capacity is sufficient to prove that moving an indivisible unit
        // cannot help here; do not wait through empty pages for that observation.
        const recoveredFreshExtentPt = Math.min(freshPageExtent(state),
          state.flow.pageContentEndBlockPt - state.flow.pageContentStartBlockPt);
        if (acquired.retryAtBlockStartPt !== undefined) {
          if (!Number.isFinite(acquired.retryAtBlockStartPt)
            || acquired.retryAtBlockStartPt <= state.flow.cursorBlockPt) {
            throw new Error('Table repositioning must advance the block cursor');
          }
          if (storyTableFit?.key !== storyTableKey) {
            storyTableFit = { key: storyTableKey, startPt: state.flow.cursorBlockPt, belowPt: 0 };
          }
          state = Object.freeze({
            ...state,
            flow: Object.freeze({
              ...state.flow,
              cursorBlockPt: acquired.retryAtBlockStartPt,
            }),
          });
          session.moveAcquisitionCursor(acquisitionLocation(state));
          continue;
        }
        const tableSourceIndex = block.source.path[0]!;
        // A fragment that starts a one-column page (or runs on from the
        // tables that do): admitPageStartNotes decides its notes, also in a
        // document whose other sections have a page-wide note area. The
        // notes of a page belong to the section that owns the page.
        const startsOneColumnPage = acquired.uprightBlockEndPt !== undefined && !acquired.requiresFreshFlowRegion
          && pageNotesOwnedByOneColumn()
          && (!state.flow.pageHasContent || (pageStartRun !== null
            && pageStartRun.pageIndex === state.flow.pageIndex
            && tableSourceIndex <= pageStartRun.lastSourceIndex + 1));
        let notes: PageStartNoteAdmission = acquired.requiresFreshFlowRegion
          ? Object.freeze({
              ids: Object.freeze([]) as readonly string[],
              layouts: Object.freeze([]) as readonly NoteLayout[],
              continuations: Object.freeze([]),
              reservePt: 0,
            })
          : startsOneColumnPage
            ? footnoteAdmissionForIds(footnoteIdsInRetainedSlice(acquired.layout), location.availableBounds.widthPt)
            : footnoteAdmission(
                acquired.layout,
                location.availableBounds.widthPt,
              );
        if (notes.reservePt === Number.MAX_VALUE && (!state.flow.pageHasContent || noteController?.holdsPartOfRows)) {
          noteController?.retryBesideCutRow(notes.ids);
        }
        // A zero-advance cell-owner host still occupies the host flow below the
        // cursor; its footnotes are admitted against that extent, as for a
        // placed paragraph frame. Other tables charge their block advance.
        const flowChargePt = (block: typeof acquired): number =>
          block.relocationBlockExtentPt ?? block.blockExtentPt;
        const inFreshRegion = (block: typeof acquired): typeof acquired => Object.freeze({
          ...block, blockExtentPt: 0, nextCursor: cursor ?? null, requiresFreshFlowRegion: true,
        });
        // #2505, Windows Word mode 15: the over-page line occupies
        // the band alone. Its reference stays here, its note starts on
        // the following page through the normal continuation queue, with no
        // body content there (`note-page`). Before mode 15 the line below
        // repeated header rows defers its note as well, but the body goes on
        // on that page above it (`next-page`): the note stays queued.
        // Apply the same queue policy to a covered page with no separate
        // note controller. The row already charges zero. Subtracting
        // a note reserve still offers zero, so retrying repeats the same
        // fragment. Commit it once and drain its notes without body content.
        // Even if every later page is covered, overflow recovery consumes
        // at least one indivisible note unit per note-only page.
        const noteAlone = notes.ids.length > 0 && (acquired.deferCellFootnote === 'note-page'
          || (emptyBodyInterval && !noteController && acquired.uprightBlockEndPt === undefined && flowChargePt(acquired) === 0));
        if (noteAlone || (notes.ids.length > 0 && acquired.deferCellFootnote === 'next-page')) {
          notes = deferredFootnotes(notes.ids);
        }
        // WORD_STORY_NARROWED_BAND_ROW_FIRST_UNIT is unmeasured beside
        // footnotes, whose area starts at the band end: a row painted past
        // the band would lie over them. A fragment that admits notes is
        // taken again as the ordinary, clipped one (the same selection, so
        // the same references).
        // Not measured below a story table: a row with footnotes, and one
        // taller than any page.
        if (fittedToStoryTables?.fit === 'below' && !acquired.requiresFreshFlowRegion
          && (notes.ids.length > 0 || notes.reservePt > 0
            || acquired.layout.rows.some((row) => row.flowBounds.heightPt > freshPageExtent(state)))) {
          fitToStoryTables('over');
          continue;
        }
        if (storyNarrowedBodyInterval() && (notes.ids.length > 0 || notes.reservePt > 0)) {
          notesKeepClipAt = narrowedBandKey;
          continue;
        }
        // `word-vertical-section-upright-block-table`: the box this fragment
        // places counts as page content for the notes admitted below
        // (committedFootnoteContentEndPt), and the tables placed with it
        // count with their notes: a run moves as one.
        candidateUprightEnd = acquired.uprightBlockEndPt === undefined || acquired.requiresFreshFlowRegion
          ? null : Object.freeze({ pageIndex: state.flow.pageIndex, endPt: acquired.uprightBlockEndPt });
        const placedWithReferenceIds = acquired.uprightBlocks?.footnoteReferenceIds;
        // The page-start run: the upright tables that directly follow one
        // another from the page's first block, a table's rows continued from
        // the page before included. None of them can move.
        const lastRunIndex = Math.max(
          acquired.uprightBlocks?.tail?.sourceIndex ?? tableSourceIndex,
          ...(acquired.uprightBlocks?.slots ?? []).map((slot) => slot.lastSourceIndex),
          tableSourceIndex,
        );
        const inPageStartRun = candidateUprightEnd !== null && (!state.flow.pageHasContent || (pageStartRun !== null
          && pageStartRun.pageIndex === state.flow.pageIndex
          && tableSourceIndex <= pageStartRun.lastSourceIndex + 1));
        if (inPageStartRun) {
          pageStartRun = Object.freeze({
            pageIndex: state.flow.pageIndex,
            lastSourceIndex: state.flow.pageHasContent
              ? Math.max(lastRunIndex, pageStartRun!.lastSourceIndex) : lastRunIndex,
          });
        }
        const cannotMove = !state.flow.pageHasContent || inPageStartRun;
        const uprightReservePt = (): number => !placedWithReferenceIds
          || placedWithReferenceIds.every((id) => notes.ids.includes(id)) ? notes.reservePt
          : Math.max(notes.reservePt, footnoteAdmissionForIds(
            [...new Set([...notes.ids, ...placedWithReferenceIds])], location.availableBounds.widthPt,
          ).reservePt);
        // A fragment of the page's start keeps its place, and so do the
        // tables and rows placed with it. The band of the page's notes is
        // decided for the whole start (admitPageStartNotes), with the notes
        // of this fragment and of what is placed with it.
        const startsPage = candidateUprightEnd !== null && cannotMove;
        if (startsPage) {
          notes = admitPageStartNotes(
            [...new Set([...notes.ids, ...(placedWithReferenceIds ?? [])])],
            location.availableBounds.widthPt, notes, uprightReservePt(),
            acquired.uprightBlocks?.exclusions.map((exclusion) => exclusion.bounds),
          );
        }
        let lastFootnoteAdmission = Object.freeze({
          ids: notes.ids,
          reservePt: notes.reservePt,
          chargePt: flowChargePt(acquired) + notes.reservePt,
        });
        const offered = acquired;
        const seenCandidates = new Set<string>();
        let fewestNotes = Number.POSITIVE_INFINITY;
        // Admission decides fit exactly as page containment will check it
        // (invariants.ts, through the shared layout-precision predicate):
        // the allocation end placeFlowNode will retain, cursor + charge,
        // against the region end net of the committed and candidate note
        // reserves. The region extent handed to the measurer is a difference
        // of page coordinates whose rounding scales with those coordinates,
        // so a table that ends a column exactly can exceed that extent by
        // several ULPs of the extent; comparing charge with the extent would
        // reject a fragment containment accepts, or accept one it rejects.
        // A fragment whose end agrees with the region end within
        // layout precision is already placed: with an unchanged
        // footnote reserve the retry request would be identical to the
        // first and would trip the fingerprint guard below. Genuine
        // overshoot still retries and still reaches that guard. An
        // allocation that charges no block extent and no reserve claims no
        // space and fits even a region the cursor has already reached.
        const admittedEndFits = (chargePt: number, reservePt: number): boolean =>
          (chargePt <= 0 && reservePt <= 0)
          || atMostWithinLayoutPrecision(
            state.flow.cursorBlockPt + chargePt,
            activeBlockEndPt(state) - state.footnoteReservePt - reservePt,
          );
        /** Where a positioned table starts below the flow cursor. */
        const flowOffsetPt = (table: typeof acquired): number => table.relocationBlockExtentPt === undefined
          ? 0 : table.relocationBlockExtentPt - table.layout.advancePt;
        const noteLinesOf = (table: typeof acquired) =>
          footnoteReferenceLineExtents(table.layout, flowOffsetPt(table));
        /** The lines of `table` that refer to notes, from its top, and how many
         * of them fit the page with their whole notes. */
        const linesWithWholeNotes = (table: typeof acquired, ids: readonly string[]) => {
          const { heightPt: bandPt, widthPt } = location.availableBounds;
          const lines = noteLinesOf(table).sort((a, b) => a.belowPt - b.belowPt);
          const inLines = new Set(lines.flatMap((line) => line.ids));
          const elsewhere = ids.filter((id) => !inLines.has(id));
          const reserveOf = (count: number) => footnoteAdmissionForIds(
            [...elsewhere, ...lines.slice(0, count).flatMap((line) => line.ids)], widthPt).reservePt;
          let count = 0;
          for (let end = lines.length; count < end;) {
            const middle = Math.ceil((count + end) / 2);
            if (lines[middle - 1]!.belowPt + reserveOf(middle) <= bandPt) count = middle;
            else end = middle - 1;
          }
          return { lines, count, reserveOf };
        };
        /** A cut table draws rules at its ends that its longer part has not. */
        const endRulesPt = (table: typeof acquired): number =>
          2 * Math.max(0, ...table.layout.borders.map((border) => border.widthPt));
        // WORD_ROW_FOOTNOTE_START: the row that would move for its minimum
        // height is cut instead, at the first of these places where the last
        // note above the cut can start: below a reference that follows the
        // minimum, at the minimum, above a reference within it. The notes of
        // the rows before it stay whole.
        void WORD_ROW_FOOTNOTE_START;
        const rowBesideFootnoteStart = (offered: typeof acquired, before: typeof acquired) => {
          const minimumPt = before.minimumRowExtentPt;
          if (minimumPt === undefined || candidateUprightEnd || services.allowFootnoteContinuation !== true) return null;
          const { heightPt: bandPt, widthPt } = location.availableBounds;
          const idsBefore = before.requiresFreshFlowRegion ? [] : footnoteIdsInRetainedSlice(before.layout);
          const rowTopPt = before.requiresFreshFlowRegion ? 0 : flowChargePt(before);
          const lines = noteLinesOf(offered)
            .filter(({ belowPt }) => belowPt > rowTopPt).sort((a, b) => b.belowPt - a.belowPt);
          const following = lines.filter(({ abovePt }) => abovePt + 1e-6 >= minimumPt);
          const inMinimum = lines.length > following.length;
          const splitsNote = compat.rowStaysAboveFootnoteStart;
          const tryCut = (extentPt: number, startsNote: boolean) => {
            // Below its minimum the row is cut as on a page no other enlarges.
            const held = extentPt < minimumPt ? requestAt(extentPt, extentPt)
              : requestAt(Math.min(bandPt, extentPt + endRulesPt(offered)));
            if (held.requiresFreshFlowRegion || held.layout.clipBounds !== undefined) return null;
            const heldPt = flowChargePt(held);
            if (heldPt <= rowTopPt || (extentPt < minimumPt && heldPt > extentPt + 1e-6)) return null;
            const ids = footnoteIdsInRetainedSlice(held.layout);
            // The row occupies its minimum, also where its lines end above it.
            const rowEndPt = Math.max(minimumPt, heldPt);
            const start = footnoteAdmissionForIds(ids, widthPt,
              startsNote && ids.length > idsBefore.length ? Math.max(0, bandPt - rowEndPt) : undefined);
            // §17.3.1.44: a note does not start with one line of several.
            const cut = start.continuations[0]?.cursor;
            if (cut?.blockIndex === 0 && cut.lineIndex === 1 && !cut.widowControlOff) return null;
            return admittedEndFits(rowEndPt, start.reservePt) ? { acquired: held, notes: start } : null;
          };
          for (const { belowPt } of following) {
            const cut = belowPt <= bandPt ? tryCut(belowPt, true) : null;
            if (cut) return cut;
          }
          const atMinimum = tryCut(splitsNote && !inMinimum && following.length > 0
            ? Math.min(bandPt, following.at(-1)!.abovePt) : minimumPt, splitsNote);
          // Nothing above the row: a cut above its reference gains it no page.
          if (atMinimum || !splitsNote || (!state.flow.pageHasContent && before.requiresFreshFlowRegion)) return atMinimum;
          for (const { abovePt } of lines.slice(following.length)) {
            const cut = tryCut(abovePt, true);
            if (cut) return cut;
          }
          return null;
        };
        // WORD_FOOTNOTED_LINE_KEPT: the first line whose note the page does not
        // hold whole stays with the start of the note, which takes the rest of
        // the page. A row that is not cut stays whole, header rows with the
        // row below them.
        void WORD_FOOTNOTED_LINE_KEPT;
        const footnotedLineKept = (table: typeof acquired) => {
          // The rows of a positioned table lie outside the text: they leave its
          // notes no room that this could give away. Notes that run through the
          // columns of the page keep the earlier cut.
          if (!compat.wordFootnotePageEnds || candidateUprightEnd || flowChargePt(table) <= 0 || noteController || notes.band
            || (activeRegion(state).columns.length > 1 && !perColumnFootnoteBands())
            || services.allowFootnoteContinuation !== true) return null;
          const { heightPt: bandPt, widthPt } = location.availableBounds;
          const { lines, count } = linesWithWholeNotes(table, []);
          const topPt = table.layout.flowBounds.yPt - flowOffsetPt(table);
          const rowEndPt = (row: (typeof table.layout.rows)[number]) => row.flowBounds.yPt + row.flowBounds.heightPt - topPt;
          const keep = (index: number, atRowEnd: boolean) => {
            const line = lines[index];
            if (!line) return null;
            const own = table.layout.rows.findIndex((row) => rowEndPt(row) + 1e-6 >= line.belowPt);
            const below = table.layout.rows[own + 1];
            const endsPt = own < 0 ? [line.belowPt] : [line.belowPt, rowEndPt(table.layout.rows[own]!),
              ...(below ? [below.flowBounds.yPt - topPt + firstLineExtentPt(below), rowEndPt(below)] : [])];
            for (let at = 0; at < endsPt.length; at += 1) {
              const endPt = endsPt[at]!;
              if (endPt > bandPt) return null;
              const held = requestAt(Math.min(bandPt, endPt + endRulesPt(table)));
              const minimumPt = held.minimumRowExtentPt;
              const ownMinimum = minimumPt !== undefined && (!below || minimumPt <= endsPt[1]! + endRulesPt(table));
              if (ownMinimum) return null;
              const ids = footnoteIdsInRetainedSlice(held.layout);
              if (held.requiresFreshFlowRegion || held.layout.clipBounds !== undefined || held.unpaintedOverflowPt
                || !line.ids.every((id) => ids.includes(id))) {
                // The row below a header row brings its minimum height.
                if (minimumPt !== undefined && minimumPt > endPt) endsPt.splice(at + 1, endsPt.length, minimumPt);
                continue;
              }
              if (atRowEnd && at === 0) return null;
              const start = admitFootnotesInOrder(ids, widthPt, Math.max(0, bandPt - flowChargePt(held)));
              const cut = start.continuations[0];
              if (cut ? !cut.cursor && compat.rowStaysAboveFootnoteStart : atRowEnd) return null;
              // The notes of the lines above stay whole. §17.3.1.44: a note
              // does not start with one line of several.
              if (cut && (lines.slice(0, index).some((above) => above.ids.includes(cut.id))
                || (cut.cursor?.blockIndex === 0 && cut.cursor.lineIndex === 1 && !cut.cursor.widowControlOff))) return null;
              return admittedEndFits(flowChargePt(held), start.reservePt) ? { acquired: held, notes: start } : null;
            }
            return null;
          };
          // The note fits below its line, but not below the row that is not cut.
          const kept = keep(count, false) ?? keep(count - 1, true);
          if (kept) return kept;
          // The rule that ends the cut takes the room of the last line of its note.
          const last = keep(count - 1, false);
          return last?.notes.continuations.length ? last : null;
        };
        /** The extent that is left for the lines of `table` that fit the page
         * with the notes they refer to: less of the table, fewer notes. */
        const extentBesideOwnNotes = (table: typeof acquired, { ids, reservePt }: typeof notes): number => {
          const { heightPt: bandPt, widthPt } = location.availableBounds;
          if (candidateUprightEnd || bandPt <= 0) return bandPt - reservePt;
          const lines = noteLinesOf(table).sort((a, b) => a.belowPt - b.belowPt);
          if (reservePt === Number.MAX_VALUE) {
            // Only the lines above the first note that the page turned down.
            const down = lines.findIndex((line) => noteController?.turnsDown(line.ids));
            return noteController?.holdsPartOfRows && down > 0 ? lines[down]!.abovePt : bandPt - reservePt;
          }
          const first = lines[0];
          if (!first) return bandPt - reservePt;
          const { count: whole, reserveOf } = linesWithWholeNotes(table, ids);
          if (notesStayWhole) {
            // Row by row, in the room beside the notes of the rows above it: the
            // notes of the lines that reach into that room take their part of
            // it, also where their line then goes on. A row that has no room
            // left beside them goes on with them.
            let roomPt = bandPt;
            for (let count = 0; count < lines.length;) {
              const { aboveRowPt } = lines[count]!;
              const start = count;
              while (count < lines.length && lines[count]!.aboveRowPt === aboveRowPt && lines[count]!.belowPt <= roomPt + 1e-6) count += 1;
              if (count === start) return roomPt;
              const isFirstRow = start === 0 && aboveRowPt < flowOffsetPt(table) + table.layout.rows[0]!.flowBounds.heightPt;
              const besidePt = bandPt - reserveOf(count);
              if (besidePt <= aboveRowPt) return isFirstRow ? besidePt : Math.min(roomPt, aboveRowPt);
              roomPt = besidePt;
              // What is left of the row goes on.
              while (count < lines.length && lines[count]!.aboveRowPt === aboveRowPt) count += 1;
            }
            return roomPt;
          }
          const count = Math.max(1, whole);
          const extentPt = bandPt - reserveOf(count);
          const next = lines[whole];
          // WORD_FOOTNOTED_LINE_KEPT: the lines above the reference stay. Before
          // mode 15 the rule below a cut row has no room beside the last of
          // them where the page has room for the line of the reference.
          if (next && compat.wordFootnotePageEnds && flowChargePt(table) > 0 && (whole > 0 || state.flow.pageHasContent)) {
            const keepsAll = compat.rowStaysAboveFootnoteStart || next.opensRow
              || next.belowPt > (whole > 0 ? extentPt : bandPt);
            const abovePt = Math.min(whole > 0 ? extentPt : bandPt, next.abovePt + (keepsAll ? 1 : -1) * endRulesPt(table));
            // A row that no page holds is cut in what its whole note leaves.
            return keepsAll && whole === 0 && next.belowPt > extentPt ? Math.max(extentPt, abovePt) : abovePt;
          }
          const after = lines[count];
          // The rows that end there fit, whatever the rounding of their sum.
          if (after) return after.belowPt <= extentPt || lines[count - 1]!.belowPt > extentPt
            ? Math.min(bandPt, after.abovePt + 1e-6) : extentPt;
          // The rows above the only reference stay on a page that its note does not fit.
          return first.belowPt > extentPt && (state.flow.pageHasContent || !atStoryNarrowedPageStart)
            ? Math.max(extentPt, Math.min(bandPt, first.aboveRowPt)) : extentPt;
        };
        /** What a page takes that starts with a row that it cannot hold whole
         * beside the row's notes, and that no other page holds either: as much
         * of the table as leaves a note its start, which continues; otherwise
         * the part of the row alone, whose notes start on the next page. */
        const atPageStartWithNotes = (offered: typeof acquired) => {
          const { heightPt: bandPt, widthPt } = location.availableBounds;
          const whole = (candidate: typeof acquired) => !candidate.requiresFreshFlowRegion
            && candidate.layout.clipBounds === undefined && !candidate.unpaintedOverflowPt;
          const candidates = [offered];
          const first = noteLinesOf(offered).sort((a, b) => a.belowPt - b.belowPt)[0];
          if (first) {
            const rowEndPt = offered.layout.rows
              .map((row) => row.flowBounds.yPt + row.flowBounds.heightPt - offered.layout.flowBounds.yPt
                + flowOffsetPt(offered))
              .find((endPt) => endPt + 1e-6 >= first.belowPt);
            const startPt = footnoteAdmissionForIds(first.ids.slice(0, 1), widthPt, Number.MAX_VALUE,
              undefined, 'minimum').reservePt;
            for (const extentPt of [rowEndPt ?? bandPt, bandPt - startPt]) {
              if (extentPt <= 0 || extentPt >= bandPt) continue;
              const cut = requestAt(extentPt, extentPt);
              if (whole(cut) && flowChargePt(cut) <= extentPt + 1e-6) candidates.push(cut);
            }
          }
          for (const candidate of candidates) {
            const roomPt = bandPt - flowChargePt(candidate);
            if (!whole(candidate) || roomPt <= 0) continue;
            const started = admitFootnotesInOrder(footnoteIdsInRetainedSlice(candidate.layout), widthPt, roomPt);
            if (admittedEndFits(flowChargePt(candidate), started.reservePt)) return { acquired: candidate, notes: started };
          }
          // Offered the page without notes, a part that is not cut stays inside it.
          const last = candidates.at(-1)!;
          const held = last.layout.clipBounds === undefined && flowChargePt(last) > bandPt ? requestAt(bandPt) : last;
          return { acquired: held, notes: deferredFootnotes(footnoteIdsInRetainedSlice(held.layout)) };
        };
        /** Whether the page or column starts with a row, below the header rows,
         * that has no room for two lines beside the whole notes of its lines
         * there; in several columns, that does not fit beside them. */
        const startsWithRowPastNotes = (table: typeof acquired): boolean => {
          const row = table.layout.rows.find((candidate) => !candidate.repeatedHeader);
          if (!row || state.flow.cursorBlockPt > state.flow.pageContentStartBlockPt + 1e-6) return false;
          const { heightPt: bandPt, widthPt } = location.availableBounds;
          const topPt = flowOffsetPt(table) + row.flowBounds.yPt - table.layout.flowBounds.yPt;
          const endPt = topPt + row.flowBounds.heightPt;
          const lines = noteLinesOf(table).filter((line) => line.aboveRowPt < endPt && line.belowPt <= bandPt + 1e-6);
          if (lines.length === 0) return false;
          const { reservePt } = footnoteAdmissionForIds(lines.flatMap((line) => line.ids), widthPt);
          return !admittedEndFits(endPt, reservePt) && (activeRegion(state).columns.length > 1
            || bandPt - reservePt + 1e-6 < topPt + 2 * (lines[0]!.belowPt - lines[0]!.abovePt));
        };
        // Mode 14 does not divide the note of a table positioned at the text,
        // and in several columns of no positioned table: the table gets what
        // the whole note leaves (WORD_FOOTNOTED_LINE_KEPT). Library policy:
        // a row that starts the page and has no such room gains nothing by
        // moving and is cut like one of any other table.
        const notesStayWhole = acquired.placement?.coordinateSpace === 'logical-body'
          && (acquired.placement.sectionFlowOwnership === 'host-flow' || activeRegion(state).columns.length > 1)
          && compat.wordFootnotePageEnds
          && !compat.rowStaysAboveFootnoteStart && !startsWithRowPastNotes(acquired);
        const keptLine = !acquired.requiresFreshFlowRegion && !notesStayWhole
          && (notes.continuations.length > 0 || !admittedEndFits(flowChargePt(acquired), notes.reservePt))
          ? footnotedLineKept(offered) : null;
        if (keptLine) ({ acquired, notes } = keptLine);
        while (
          !acquired.requiresFreshFlowRegion
          // The page's start is placed where it is with the band decided for it.
          && !notes.band
          && !admittedEndFits(flowChargePt(acquired), notes.reservePt)
        ) {
          const fingerprint = JSON.stringify({
            advancePt: acquired.blockExtentPt,
            chargePt: flowChargePt(acquired),
            nextCursor: acquired.nextCursor ?? null,
            noteIds: notes.ids,
            reservePt: notes.reservePt,
            // A cursor's position, not the lines a cut paragraph goes on in.
          }, (key, value: unknown) => (key === 'cutParagraph' ? undefined : value));
          if (seenCandidates.has(fingerprint)) {
            // `word-vertical-section-upright-block-table`: an upright table
            // that stays where it is in less block extent (first on its
            // page, or of a multi-column section) keeps its place and notes.
            // Not with notes that the page's note area turned down and no
            // layout holds: a table that cannot move would print without
            // them, so they go through the admission every block has.
            if (acquired.uprightBlockEndPt !== undefined && !(cannotMove
              && lastFootnoteAdmission.ids.length > 0 && lastFootnoteAdmission.reservePt === Number.MAX_VALUE)) break;
            assertAdmission(lastFootnoteAdmission.ids, lastFootnoteAdmission.reservePt, lastFootnoteAdmission.chargePt);
            // A part taller than an empty page that is not cut in less extent (a
            // row of rotated text, header rows with a merged row below them)
            // crosses the end of a region that has other content or a note, and
            // the layout fails (BOTTOM_MARGIN_INVASION). It goes on until a
            // region is empty.
            const crossesRegion = acquired.layout.clipBounds === undefined
              && (state.flow.pageHasContent || state.footnoteReservePt > 0)
              && flowChargePt(acquired) > freshPageExtent(state);
            if (crossesRegion && notes.ids.length === 0) {
              acquired = inFreshRegion(acquired);
              break;
            }
            if (lastFootnoteAdmission.reservePt > 0
              && lastFootnoteAdmission.chargePt > freshNotePageExtent(state)) break;
            if ((state.flow.pageHasContent || state.footnoteReservePt > 0) && lastFootnoteAdmission.reservePt > 0
              && admittedEndFits(flowChargePt(acquired), 0)) {
              // ECMA-376 §17.11.23: a footnote is placed on the page of its
              // reference. The fragment fits here alone but re-measuring
              // returned it unchanged (its charge does not depend on the
              // extent offered: a zero-advance cell-owner host), so this
              // region cannot also hold its notes. A fresh page can (the
              // oversized case broke out above): the fragment moves there
              // with its notes, as a paragraph whose notes do not fit does.
              acquired = inFreshRegion(acquired);
              break;
            }
            if (!state.flow.pageHasContent && acquired.placement?.coordinateSpace === 'upright-physical'
              && lastFootnoteAdmission.chargePt > freshNotePageExtent(state)) {
              // A §17.6.20 upright table charges its grid width as block
              // advance (takeUprightFlowFragment, WORD_VERTICAL_UPRIGHT_TABLE_ROW_FIT),
              // which no region reduces. Wider than a fresh band, it stays
              // there and overflows it, as an indivisible block does (#2409).
              break;
            }
            if (crossesRegion && (state.flow.pageHasContent || services.allowFootnoteContinuation !== true)) {
              acquired = inFreshRegion(acquired);
              break;
            }
            // No page holds the fragment with its notes (atPageStartWithNotes); a
            // page with content gives it and its notes to the next one.
            if (services.allowFootnoteContinuation === true) break;
            throw new LayoutInvariantError('NON_CONVERGENCE', 'Table footnote admission did not converge');
          }
          seenCandidates.add(fingerprint);
          availableBlockExtentPt = Math.max(0, notes.ids.length < fewestNotes
            ? extentBesideOwnNotes(acquired, notes) : location.availableBounds.heightPt - notes.reservePt);
          fewestNotes = Math.min(fewestNotes, notes.ids.length);
          const previousAcquisition = acquired;
          // WORD_STORY_NARROWED_BAND_ROW_FIRST_UNIT, at a story-narrowed page
          // start only: a fragment clipped at
          // the band end of a page it starts is over every page, and its
          // notes are placed with it wherever it goes, so no fresh page
          // offers it more than the band its notes leave here. It is clipped
          // at that band instead of asking for a page that cannot hold it
          // with its notes. Notes that leave no band keep the path below.
          // The same holds on any page for a row clipped because its
          // authored track exceeds every band (#2495). Retried at the band
          // its notes leave, it is the same row, which keeps charging only
          // its band even where its first line now exceeds that band and is
          // recovered as an over-band unit.
          // A table nested in the row clipped for its own authored track
          // (TableFragmentContext.clipsNestedOverBandTrack) leaves the body
          // fragment itself unclipped; it is retried the same way.
          const authoredTrackRetry = acquired.clipsAuthoredTrack === true
            && !state.flow.pageHasContent && availableBlockExtentPt > 0;
          acquired = (atStoryNarrowedPageStart && !state.flow.pageHasContent
            && acquired.layout.clipBounds !== undefined && availableBlockExtentPt > 0) || authoredTrackRetry
            ? requestAt(availableBlockExtentPt, Math.min(availableBlockExtentPt, freshPageExtent(state)))
            : requestAt(availableBlockExtentPt);
          if (notes.reservePt === Number.MAX_VALUE && availableBlockExtentPt === 0 && state.flow.pageHasContent
            && !acquired.requiresFreshFlowRegion && acquired.placement?.coordinateSpace === 'logical-body') {
            // A positioned table that starts above the flow cursor, or is
            // placed on the page, takes rows also in no extent below the
            // cursor. The page turned down their notes: the rows go on.
            acquired = Object.freeze({
              ...acquired, blockExtentPt: 0, nextCursor: cursor ?? null, requiresFreshFlowRegion: true,
              ...(acquired.placement.sectionFlowOwnership === 'page' ? { requiresFreshPage: true as const } : {}),
            });
          }
          const heldRow = rowBesideFootnoteStart(offered, acquired);
          if (heldRow) {
            ({ acquired, notes } = heldRow);
            break;
          }
          if (acquired.requiresFreshFlowRegion && !state.flow.pageHasContent && availableBlockExtentPt > 0) {
            // WORD_AUTHORED_ROW_HEIGHT_PAGE_BOUNDARY: the notes go with the
            // row, so a fresh page leaves it no more than this band. A row
            // that is cut there keeps its notes; an exact row is not cut.
            const cut = requestAt(availableBlockExtentPt, Math.min(availableBlockExtentPt, freshPageExtent(state)));
            if (!cut.requiresFreshFlowRegion && cut.layout.clipBounds === undefined && !cut.unpaintedOverflowPt
              && cut.blockExtentPt <= availableBlockExtentPt + 1e-6) acquired = cut;
          }
          if (authoredTrackRetry && !acquired.requiresFreshFlowRegion && acquired.layout.clipBounds !== undefined
            && acquired.clipsAuthoredTrack !== true) {
            acquired = Object.freeze({ ...acquired, unpaintedOverflowPt: 0, clipsAuthoredTrack: true as const });
          }
          if (recoveryAllowed('footnote', notes.ids) && acquired.requiresFreshFlowRegion && !state.flow.pageHasContent
            && (noteController ? incomingTailSourceIds.size === 0 : state.footnoteReservePt === 0)
            && lastFootnoteAdmission.chargePt + state.footnoteReservePt > recoveredFreshExtentPt) {
            // The note's first unit is indivisible even beside the smallest
            // body row. Moving to the same fresh geometry cannot help: retain
            // the original body fragment and its note's overflow plan.
            acquired = previousAcquisition;
            break;
          }
          notes = acquired.requiresFreshFlowRegion
            ? Object.freeze({
                ids: Object.freeze([]) as readonly string[],
                layouts: Object.freeze([]) as readonly NoteLayout[],
                continuations: Object.freeze([]),
                reservePt: 0,
              })
            : footnoteAdmission(
                acquired.layout,
                location.availableBounds.widthPt,
              );
          if (!acquired.requiresFreshFlowRegion) {
            lastFootnoteAdmission = Object.freeze({
              ids: notes.ids,
              reservePt: notes.reservePt,
              chargePt: flowChargePt(acquired) + notes.reservePt,
            });
          }
        }
        /** Where the fragment ends on the page. A floating table charges the
         * flow nothing, but notes that take its room would lie over it. */
        const tableContentEndPt = (): number => {
          const { yPt, heightPt } = acquired.layout.clipBounds ?? acquired.layout.flowBounds;
          return acquired.requiresFreshFlowRegion || candidateUprightEnd ? 0 : yPt + heightPt;
        };
        // The notes of the page cover a part of the row's first line, or of a
        // positioned table's first row, which is not clipped there. A page
        // takes at least that, so the notes leave it its room.
        const coversPositioned = acquired.placement?.coordinateSpace === 'logical-body'
          && acquired.placement.sectionFlowOwnership === 'host-flow'
          && acquired.placement.yPt + acquired.layout.advancePt > activeBlockEndPt(state) - state.footnoteReservePt + 1e-6
          && acquired.placement.yPt + acquired.layout.advancePt <= activeBlockEndPt(state) + 1e-6;
        const covered = noteController !== undefined && state.footnoteReservePt > 0 && !state.flow.pageHasContent
          && !acquired.requiresFreshFlowRegion && services.allowFootnoteContinuation === true
          && (coversPositioned || (acquired.layout.clipBounds !== undefined && acquired.clipsAuthoredTrack !== true
            && requestAt(freshPageExtent(state)).layout.clipBounds === undefined));
        if (!acquired.requiresFreshFlowRegion && !notes.band && !candidateUprightEnd && (notes.ids.length > 0 || covered)
          && (services.allowFootnoteContinuation === true || noteController)
          && (covered || !admittedEndFits(flowChargePt(acquired), notes.reservePt))) {
          if (noteController && !covered && state.flow.pageHasContent) {
            // An empty page has more room for the row and its notes. Only
            // there does the page keep what it cannot admit.
            acquired = inFreshRegion(acquired);
          } else if (noteController) {
            if (covered) noteController.covered(notes.ids);
            noteController.hold(notes.ids, Math.min(
              location.availableBounds.heightPt + state.footnoteReservePt - flowChargePt(acquired),
              state.flow.pageContentEndBlockPt - tableContentEndPt()));
          } else if (state.footnoteReservePt === 0 && (!state.flow.pageHasContent || startsFullRegion)) {
            ({ acquired, notes } = atPageStartWithNotes(acquired));
          } else if (notes.reservePt === Number.MAX_VALUE) {
            notes = deferredFootnotes(notes.ids);
          } else {
            // An empty page takes the part that leaves the notes their room.
            acquired = inFreshRegion(acquired);
          }
        }
        if (acquired.requiresFreshFlowRegion && pageStoryTableIds && fittedToStoryTables
          && fittedToStoryTables.fit !== 'over'
          && (fittedToStoryTables.fit === undefined || !state.flow.pageHasContent)) {
          // The story tables moved the fragment down and it does not fit there.
          // Every page repeats them, so an empty page must take something.
          fitToStoryTables(fittedToStoryTables.fit === undefined ? 'above'
            : fittedToStoryTables.fit === 'above' && fittedToStoryTables.belowPt < state.flow.pageContentEndBlockPt - state.footnoteReservePt
              ? 'below' : 'over');
          continue;
        }
        if (acquired.requiresFreshFlowRegion) {
          // Notes that a page with content turned down go with the row.
          if (!state.flow.pageHasContent || lastFootnoteAdmission.reservePt !== Number.MAX_VALUE) {
            assertAdmission(lastFootnoteAdmission.ids, lastFootnoteAdmission.reservePt, lastFootnoteAdmission.chargePt);
          }
          const rebasesFloatingTableOnFreshFrame = !state.flow.pageHasContent
            && acquired.nextCursor?.floatingContinuationFrame === 'fresh-text'
            && cursor?.floatingContinuationFrame !== 'fresh-text';
          // A floating continuation frame or an owner-segment entry is state
          // the next region's request must carry; plain tables keep theirs.
          if (acquired.nextCursor?.floatingContinuationFrame !== undefined
            || acquired.nextCursor?.ownerSegmentEntry !== undefined) {
            cursor = acquired.nextCursor;
          }
          if (rebasesFloatingTableOnFreshFrame) continue;
          cursor = enteringFreshRegion(cursor);
          // A recovered note area that no page holds with its row is taken by
          // an empty page (above), not by an empty column of this one.
          // A column with notes of its own is as good as a page.
          const overPage = !perColumnFootnoteBands()
            && lastFootnoteAdmission.reservePt > 0 && lastFootnoteAdmission.reservePt !== Number.MAX_VALUE
            && lastFootnoteAdmission.chargePt > recoveredFreshExtentPt && recoveryAllowed('footnote', lastFootnoteAdmission.ids);
          yield* commitTransition(
            acquired.requiresFreshPage || overPage
              ? advanceToPage(state.flow, state.flow.section, 'overflow')
              : advanceColumnOrPage(state.flow, 'overflow'),
            entryIndex,
          );
          continue;
        }
        if (
          !cannotMove
          && footnoteReserveInvadesCommittedPageContent(candidateUprightEnd ? uprightReservePt() : notes.reservePt)
        ) {
          // The acquired table is already a coherent row fragment. A fresh
          // physical page preserves it; another same-page column cannot create
          // more room for the page-wide note band.
          cursor = enteringFreshRegion(cursor);
          yield* commitTransition(
            advanceToPage(state.flow, state.flow.section, 'overflow'),
            entryIndex,
          );
          continue;
        }
        // A table placed from the margin or the page keeps its place in every
        // column: its next part goes to the next page, not over the last one.
        const placed = cursor && !cannotMove && acquired.placement?.coordinateSpace === 'logical-body'
          && activeRegion(state).writingMode === 'horizontal-tb' ? acquired.placement : undefined;
        if (placed && state.pages.at(-1)!.accumulator.paint.some(({ node }) => {
          if (node.kind !== 'table' || node.ordinaryFlow !== false || node.flowDomainId === location.flowDomainId
            || sourceKey(node.source) !== sourceKey(block.source)) return false;
          const { xPt, yPt, widthPt, heightPt } = node.flowBounds;
          return placed.xPt < xPt + widthPt - FLOAT_OVERLAP_EPS
            && placed.xPt + acquired.layout.flowBounds.widthPt > xPt + FLOAT_OVERLAP_EPS
            && placed.yPt < yPt + heightPt - FLOAT_OVERLAP_EPS
            && placed.yPt + acquired.layout.advancePt > yPt + FLOAT_OVERLAP_EPS;
        })) {
          cursor = enteringFreshRegion(cursor);
          yield* commitTransition(advanceToPage(state.flow, state.flow.section, 'overflow'), entryIndex);
          continue;
        }
        state = acceptPageNode(
          state,
          acquired.layout,
          block.source,
          acquired.blockExtentPt,
          fragmentStartKey,
          acceptedOccurrenceIds,
          allocations,
          acquired.placement,
        );
        if (startsOneColumnPage) oneColumnStartPage = state.flow.pageIndex;
        if (startsPage) commitPageStartNotes(notes);
        else commitFootnotes(notes.ids, notes.layouts, notes.continuations, tableContentEndPt());
        if (acquired.flowRegistryDelta) {
          session.commitFlowRegistryDelta(bindTableFlowRegistryDeltaToAcceptedOccurrence(
            acquired.flowRegistryDelta,
            acquired.layout,
            bodyOccurrenceKey(block.source, location.flowDomainId, fragmentStartKey),
          ));
        }
        // `word-vertical-section-upright-block-table`
        if (acquired.uprightBlocks) session.commitUprightBlocks?.(acquired.uprightBlocks);
        candidateUprightEnd = null;
        if (uprightPinPage === state.flow.pageIndex) {
          const pin = uprightPins.get(uprightPinKey(sourceKey(block.source), fragmentStartKey));
          if (pin) pin.consumed = true;
        }
        if (fragmentStartKey === tableFragmentStartKey(undefined)) {
          settlePlacedPageTable(block.source, entryIndex);
          settlePlacedTextTable(block.source, acquired.nextCursor != null);
        }
        cursor = acquired.nextCursor ?? undefined;
        unwrappedLocation = undefined;
        complete = cursor === undefined;
        // WORD_OVER_PAGE_CELL_BREAK_OCCUPANCY:
        // clipped cell content counts a physical continuation page before a
        // following authored page break. The continuation page's normal-flow
        // cursor stays at its top: without a break, the next paragraph starts
        // there, not after the invisible remainder. The 500pt/800pt controls
        // bracketed a 648pt body band; use retained overflow height rather
        // than a fixed extra-page allowance.
        // The over-page line's continuation page belongs to its note
        // alone. Drain it before scanning anchors for the next body unit.
        if (noteAlone) yield* drainPendingFootnotes(entryIndex);
        let hiddenOverflowPt = noteAlone ? 0 : acquired.unpaintedOverflowPt ?? 0;
        const endsPage = acquired.endsPhysicalPage === true || noteAlone;
        rowEndsPhysicalPage = endsPage
          || fittedToStoryTables?.fit === 'over' || fittedToStoryTables?.fit === 'below';
        if (hiddenOverflowPt > 0) {
          if (!Number.isFinite(hiddenOverflowPt)) throw new Error('Table overflow extent must be finite');
          // A body's usable extent may differ on first/even/odd pages because
          // header/footer reserves vary. For budget preflight, the full page
          // dimension is only an upper bound; actual charging below uses each
          // destination page's reserved body interval.
          const maxPageExtentPt = Math.max(
            state.flow.section.geometry.pageWidth,
            state.flow.section.geometry.pageHeight,
          );
          if (!Number.isFinite(maxPageExtentPt) || maxPageExtentPt <= 0) {
            throw new Error('Table overflow requires a finite positive page extent');
          }
          const minimumContinuationPages = Math.ceil(hiddenOverflowPt / maxPageExtentPt);
          if (state.flow.pageIndex + minimumContinuationPages >= maxPages) {
            throw new Error(`Document page budget exceeded (${maxPages} pages)`);
          }
          // Only the final hidden-occupancy page can later receive a body
          // reference and replay. Its source resumes after this accepted table,
          // or at the table's retained source cursor if it still continues.
          currentEntryResume = () => cursor ? tableResume() : { kind: 'entry', entryIndex: entryIndex + 1 };
          let overflowPages = 0;
          while (hiddenOverflowPt > 0) {
            const pageExtentPt = freshPageExtent(state);
            if (!Number.isFinite(pageExtentPt) || pageExtentPt < 0) {
              throw new Error('Table overflow requires a finite page extent');
            }
            // Library policy (#2443; no Word control covers it yet): an empty
            // body interval (a header or footer covering the body area) can
            // hold none of the hidden overflow, so charging stops at the last
            // page that has a band, and the content after the table continues
            // from the flow position there.
            if (pageExtentPt === 0) break;
            const hasMoreHiddenPages = hiddenOverflowPt > pageExtentPt;
            yield* commitTransition(
              advanceToPage(state.flow, state.flow.section, 'overflow'),
              entryIndex,
              false,
              hasMoreHiddenPages,
            );
            hiddenOverflowPt -= pageExtentPt;
            overflowPages += 1;
          }
          // The overflow has ended the page of a row at a story table.
          if (overflowPages > 0) rowEndsPhysicalPage = endsPage;
          if (overflowPages > 1) severalPageOverflowEndPage = state.flow.pageIndex;
          cursor = enteringFreshRegion(cursor);
          currentEntryResume = tableResume;
        } else if (cursor && acquired.continuesInRegion) {
          session.moveAcquisitionCursor(acquisitionLocation(state));
        } else if (cursor && cursor.ownerSegmentEntry !== 'same-region') {
          // An empty body interval holds one row per page (#2443,
          // LIBRARY_OVER_PAGE_TABLE_CELL_UNIT_CLIP): every column of the page
          // shares that empty interval, so the table continues on the next
          // page, not in the next column. A whole row placed past a
          // story-narrowed band ends its page the same way
          // (WORD_STORY_NARROWED_BAND_ROW_FIRST_UNIT), and so do kept rows
          // longer than a column in mode 15 (WORD_KEEP_NEXT_ROW).
          yield* commitTransition(
            rowEndsPhysicalPage || emptyBodyInterval
              ? advanceToPage(state.flow, state.flow.section, 'overflow')
              : advanceColumnOrPage(state.flow, 'overflow'),
            entryIndex,
          );
        }
      }
      if (rowEndsPhysicalPage) {
        // WORD_STORY_NARROWED_BAND_ROW_FIRST_UNIT: the last row of the table
        // was placed whole past the band, so the page ends with it, its
        // remaining columns included. So does a table that ends on a page
        // whose header rows were left out above an exact row in mode 15
        // (WORD_OVER_BAND_EXACT_ROW). What follows starts the next page, as
        // after a float kept at a region start (above); nothing follows the
        // last block of the document, so no page is added there.
        let nextIndex = entryIndex + 1;
        while (input.sequence[nextIndex]?.kind === 'consume-source') nextIndex += 1;
        const next = input.sequence[nextIndex];
        if (next?.kind === 'authored-break' || next?.kind === 'begin-section') breakLineDeclinedEntryIndex = nextIndex;
        if ((next?.kind === 'begin-section'
          && (next.section.startType === 'continuous' || next.section.startType === 'nextColumn'))
          || (next?.kind === 'authored-break' && next.break === 'column')) {
          keptHostFloatEndsPage = true;
        } else if (next?.kind === 'body-block' || next?.kind === 'adjacent-table-group') {
          yield* commitTransition(advanceToPage(state.flow, state.flow.section, 'overflow'), entryIndex + 1);
        } else if (next === undefined) {
          wholeRowEndsLastBodyPage = true;
        }
      }
    }
    session.moveAcquisitionCursor(acquisitionLocation(state));
  }
      // The last page closes here: its pins are settled like any page's.
      settleUprightPinsBeforePageClose();
      settleTextTablesBeforeColumnClose();
      beforeNotePageClose();
      settleStaleBalancesBeforePageClose();
      settleHostDrawingsBeforePageClose();
      settleBalanceBeforePageClose();
      settlesHostDrawings = false;
      break;
    } catch (error) {
      const capacityRecovery = error instanceof NoteOverflowRecoveryRequired
        && canRecoverOnPage && notePolicy?.recover(error) === true;
      if (error instanceof OpenedPageReserveObservation) throw error;
      const uprightReplay = error instanceof PinnedTablePageReplay
        || (!capacityRecovery && !(error instanceof PageNoteReplay)
          && (dropUprightPinsAfterFailure() || dropTextTablePins() || dropPageTablePins() || dropHostDrawingsAfterFailure()));
      if (!capacityRecovery && !uprightReplay && !(error instanceof PageNoteReplay)) noteProgress.fail(error);
      const mark = error instanceof PinnedTablePageReplay ? error.mark : undefined;
      awaitedCut = null;
      resumeEntry = (mark?.restore ?? restorePageCheckpoint)();
      restartEntryIndex = resumeEntry.entryIndex;
      if (mark) {
        resetNotePage();
        continue;
      }
      session.resetPageAcquisition(acquisitionLocation(state));
      registerPageStoryTables();
      // The page's upright block pins hold for every layout of it, and are
      // registered first: a drawing placed when the page's layout starts
      // lies below the pinned tables.
      uprightReplayPending = false;
      foundDrawingPins = new Map();
      drawingReplayPending = false;
      candidateUprightEnd = null;
      pageTables.reached.clear();
      pageTables.waits = false;
      pageTables.unpinned.clear();
      textTables.reached.clear();
      textTables.marks.length = 0;
      textTables.pins.forEach((pin, key) => textTables.pins.set(key, { ...pin, mark: undefined }));
      for (const pin of uprightPinsOf(state.flow.pageIndex).values()) {
        pin.consumed = false;
        session.commitUprightBlocks?.(pin.registration);
      }
      yield* prescanPageAnchors(state, restartEntryIndex);
      if (capacityRecovery || uprightReplay) {
        resetNotePage();
        replayIncomingNotes = true;
      } else installModernNoteArea();
    }
  }
  currentEntryResume = () => ({ kind: 'entry', entryIndex: input.sequence.length });
  // Every body table has been reached: nothing is left to release.
  uprightPinPage = -1;
  uprightPins = new Map();
  uprightDrawingPins = new Map();
  textTables.page = -1;
  pageTables.page = -1;
  // ECMA-376 §17.11.22: document-end notes are flow following the main
  // story, not decoration of its terminal page. Paginate them here through
  // the same column/page transitions, before draining footnote tails, so
  // incoming footnotes constrain each destination and NUMPAGES/header/footer
  // convergence observes every note-only page. Composition only paints the
  // already acquired occurrences below; it must never catch capacity and
  // silently omit a note suffix.
  const endnoteLayoutsByPage = new Map<number, NoteLayout[]>();
  const endnoteReferencePages = new Map<string, number>();
  for (const draft of state.pages) for (const { layer, node } of draft.accumulator.paint) {
    if (layer !== 'body' || (node.kind !== 'paragraph' && node.kind !== 'table')) continue;
    for (const id of endnoteIdsInRetainedSlice(node)) {
      if (!endnoteReferencePages.has(id)) endnoteReferencePages.set(id, draft.accumulator.pageIndex);
    }
  }
  const endnoteReferencePageIndexOf = (id: string) => endnoteReferencePages.get(id);
  const endnoteIds = (input.endnoteIds ?? []).filter(id => endnoteReferencePages.has(id));
  if (endnoteIds.length > 0 && !session.layoutNotes) {
    throw new Error('Document-end notes require a note-capable layout session');
  }
  // Continuation belongs to the endnote area, not just an individual note:
  // §17.11.4 applies also when the next band starts with a new note.
  let endnoteFlowStarted = false;
  if (wholeRowEndsLastBodyPage && endnoteIds.length > 0) {
    yield* commitTransition(advanceToPage(state.flow, state.flow.section, 'overflow'), input.sequence.length);
  }
  if (endnoteIds.length > 0) endnoteFlowStartPage = state.flow.pageIndex;
  // `word-vertical-section-upright-block-table`: an upright table adds no
  // flow advance. Word continues the document-end notes in the strips
  // after the last paragraph, their separator included, and the strips
  // meeting a table start below it or, with no room there, resume past it,
  // as body text does: the notes are laid out at the flow position and wrap
  // around the page's upright blocks (wrapsUprightBlocks), at every column
  // and page they reach (a column starts at the region's block start, which
  // can lie inside a table's box), in a multi-column section as in one
  // column (library policy there; the controls have one column).
  // A page-wide endnote area (WORD_PAGE_WIDE_ENDNOTE_AREA) balances its
  // columns from a common top, and a note holding a table, a frame, a
  // floating object or a shaded or bordered paragraph, or whose separator
  // does not, does not flow as text around the tables
  // (endnoteFlowsAroundUprightBlocks), nor do the endnotes of a section whose
  // footnotes lie beneath the text, nor of a document that anchors a
  // drawing, frame or floating table in any story: those start past the boxes
  // instead, clear of the tables (library policy, not measured).
  const clearUprightBoxesForEndnotes = (): void => {
    const registeredUprightEndPt = session.uprightOccupiedBlockEndPt?.() ?? Number.NEGATIVE_INFINITY;
    if (registeredUprightEndPt > state.flow.cursorBlockPt) {
      state = Object.freeze({ ...state, flow: Object.freeze({ ...state.flow,
        cursorBlockPt: Math.min(registeredUprightEndPt, activeBlockEndPt(state)),
      }) });
    }
  };
  const modernEndnotes = compat.pageWideEndnoteArea && activeRegion(state).columns.length > 1;
  if (modernEndnotes) {
    let pending: readonly PageNoteSource[] = endnoteIds.map(id => Object.freeze({ id, cursor: null }));
    while (pending.length > 0) {
      clearUprightBoxesForEndnotes();
      const region = activeRegion(state);
      const section = region.section;
      const columns = region.columnFlowDirection === 'rtl' ? [...section.columns].reverse() : section.columns;
      const topPt = Math.max(state.flow.cursorBlockPt, state.flow.deepestColumnBlockPt);
      const capacityPt = Math.max(0, region.blockEndPt - state.footnoteReservePt - topPt);
      const band = `endnotes:page:${state.flow.pageIndex}:band:${region.id}`;
      const continuingPage = endnoteFlowStarted;
      // WORD_PAGE_WIDE_ENDNOTE_AREA: mode 15 flows a common area below
      // balanced body columns, using each authored column's own width.
      let separatorAdvancePt: number | undefined;
      let area: PageNoteFlow;
      try {
        area = (recoveryAllowed('endnote', pending.map(source => source.id)) ? flowPageNoteArea : balancePageNoteArea)({ sources: pending, columnCount: columns.length, capacityPt,
          acquire(source, columnIndex, firstInColumn, availablePt, offsetPt) {
            const column = columns[columnIndex]!;
            return acquireNoteColumnPartition(session, {
              kind: 'endnote', referenceIds: [source.id], pageIndex: state.flow.pageIndex,
              section, firstOnPage: firstInColumn, continuing: continuingPage,
              referencePageIndexOf: endnoteReferencePageIndexOf,
              ...(columnIndex > 0 && firstInColumn && separatorAdvancePt !== undefined
                ? { blankLeadingAdvancePt: separatorAdvancePt } : {}),
              bandTranslationPt: Object.freeze({ xPt: 0, yPt: topPt + offsetPt }),
              container: { id: `${band}:${columnIndex}`, kind: 'endnote', capacity: 'unbounded', bounds: {
                xPt: column.xPt, yPt: 0, widthPt: column.wPt, heightPt: section.geometry.pageHeight,
              } },
            }, source.cursor, availablePt, partitionFootnote, undefined,
            recoveryAllowed('endnote', [source.id]) && topPt === state.flow.regionStartBlockPt && state.footnoteReservePt === 0 && firstInColumn
              ? 'overflow' : undefined, note => {
              if (columnIndex === 0 && firstInColumn) separatorAdvancePt = note.leading?.advancePt ?? note.story.flowBounds.yPt - note.flowBounds.yPt;
            });
          },
        });
      } catch (error) {
        if (notePolicy?.recover(error)) continue;
        throw error;
      }
      if (area.chunks.length === 0) {
        if (topPt === state.flow.regionStartBlockPt && state.footnoteReservePt === 0) {
          const error = new NoteOverflowRecoveryRequired('endnote', [pending[0]!.id],
            new NoteCapacityExceededError('endnote', state.flow.pageIndex, band));
          if (notePolicy?.recover(error)) continue;
          throw error;
        }
      } else {
        endnoteLayoutsByPage.set(state.flow.pageIndex, area.chunks.map(chunk => translateNoteLayout(chunk.layout,
          { xPt: 0, yPt: topPt + chunk.offsetPt - chunk.layout.flowBounds.yPt })));
        area.chunks.forEach(chunk => noteProgress.retainNote(chunk.layout));
        pending = area.remaining;
        endnoteFlowStarted = true;
        state = Object.freeze({ ...state, flow: Object.freeze({ ...state.flow,
          pageHasContent: true, cursorBlockPt: topPt + area.heightPt,
          deepestColumnBlockPt: topPt + area.heightPt,
        }) });
      }
      if (pending.length > 0) {
        yield* commitTransition(advanceToPage(state.flow, state.flow.section, 'overflow'), input.sequence.length);
      }
      observer?.onPageDrafts?.(state.pages);
      yield state.pages.length;
    }
  }
  let endnoteBand = '';
  for (const id of modernEndnotes ? [] : endnoteIds) {
    let cursor: FootnoteCursor | null = null;
    let complete = false;
    let flowingNote: boolean | undefined;
    while (!complete) {
      // Only upright text exclusions (the boxes and their text clearance)
      // reaching past the cursor leave the notes anything to wrap around;
      // elsewhere (every horizontal page among them) the notes are laid out
      // as before, without asking whether they could.
      // WORD_FOOTNOTE_BENEATH_TEXT footnotes follow the page's endnotes, not
      // the upright boxes, so the endnotes of such a section keep the boxes
      // clear and the footnotes after them do too (library policy).
      const wraps = (session.uprightExclusionBlockEndPt?.() ?? Number.NEGATIVE_INFINITY) > state.flow.cursorBlockPt
        && (flowingNote ??= session.endnoteFlowsAroundUprightBlocks?.(id) === true)
        && sessionBeneathTextSections.get(session)?.has(state.flow.section.sectionOccurrenceId) !== true;
      if (!wraps) clearUprightBoxesForEndnotes();
      // A column whose notes wrap around upright tables is not empty at its
      // start: a note that fits none of its room moves to the next column or
      // page, and only a column with nothing in it admits note overflow.
      const columnEmpty = state.flow.cursorBlockPt === state.flow.regionStartBlockPt
        && state.footnoteReservePt === 0 && !wraps;
      const location = acquisitionLocation(state);
      const band = `endnotes:page:${state.flow.pageIndex}`
        + (activeRegion(state).columns.length > 1 ? `:band:${activeRegion(state).id}:${state.flow.columnIndex}` : '');
      let partition: ReturnType<typeof acquireNoteColumnPartition>;
      try {
        partition = acquireNoteColumnPartition(session, {
          kind: 'endnote', referenceIds: Object.freeze([id]), pageIndex: state.flow.pageIndex,
          section: location.section, firstOnPage: band !== endnoteBand,
          bandTranslationPt: Object.freeze({ xPt: 0, yPt: state.flow.cursorBlockPt }),
          ...(wraps ? { wrapsUprightBlocks: true as const } : {}),
          continuing: endnoteFlowStarted,
          referencePageIndexOf: endnoteReferencePageIndexOf,
          container: { id: band, kind: 'endnote', capacity: 'unbounded', bounds: {
            xPt: location.availableBounds.xPt, yPt: 0,
            widthPt: location.availableBounds.widthPt, heightPt: location.section.geometry.pageHeight,
          } },
        }, cursor, location.availableBounds.heightPt, partitionFootnote, undefined,
          recoveryAllowed('endnote', [id]) && columnEmpty ? 'overflow' : undefined);
      } catch (error) {
        if (notePolicy?.recover(error)) continue;
        throw error;
      }
      if (!partition) {
        if (columnEmpty) {
          const error = new NoteOverflowRecoveryRequired('endnote', [id],
            new NoteCapacityExceededError('endnote', state.flow.pageIndex, band));
          if (notePolicy?.recover(error)) continue;
          throw error;
        }
        yield* commitTransition(advanceColumnOrPage(state.flow, 'overflow'), input.sequence.length);
        continue;
      }
      const placed = translateNoteLayout(partition.fragment, {
        xPt: 0, yPt: state.flow.cursorBlockPt - partition.fragment.flowBounds.yPt,
      });
      const retained = endnoteLayoutsByPage.get(state.flow.pageIndex) ?? [];
      retained.push(placed);
      noteProgress.retainNote(placed);
      endnoteLayoutsByPage.set(state.flow.pageIndex, retained);
      endnoteBand = band;
      endnoteFlowStarted = true;
      state = Object.freeze({ ...state, flow: placeFlowNode(state.flow, placed, placed.advancePt).state });
      cursor = partition.nextCursor;
      complete = cursor === null;
      if (!complete) yield* commitTransition(advanceColumnOrPage(state.flow, 'overflow'), input.sequence.length);
      observer?.onPageDrafts?.(state.pages);
      yield state.pages.length;
      if (observer?.shouldPublish(state.pages.length)) {
        processedEntries = input.sequence.length;
        observer.publish(paginationPassResult(state, owners, session, allocations,
          footnoteReserveByPage, footnoteLayoutsByPage, footnoteHostShiftsByPage,
          anchorInputs, serializedAnchorInputs, frameObservations,
          frameAnchorObservations, endnoteLayoutsByPage), input.sequence.length, notePublicationPageLimit);
      }
    }
  }
  // A note may outlive the final body block; consume the generator so its
  // physical-page transition commits and the pending line cursor advances.
  yield* drainPendingFootnotes(input.sequence.length);
  // A page object on a page past the content: the document runs to its page
  // with empty pages, as LibreOffice extends it (ODF §19.758).
  const lastPageObjectIndex = Math.max(-1, ...(input.pageObjects ?? []).map((object) => object.pageIndex));
  while (state.flow.pageIndex < lastPageObjectIndex) {
    yield* commitTransition(
      advanceToPage(state.flow, state.flow.section, 'overflow'),
      input.sequence.length,
    );
    observer?.onPageDrafts?.(state.pages);
    yield state.pages.length;
  }
  noteProgress.assertProgress();
  const reservedPages = new Set([
    ...footnoteReserveByPage.keys(),
    ...footnoteLayoutsByPage.keys(),
  ]);
  for (const pageIndex of reservedPages) {
    const reservePt = footnoteReserveByPage.get(pageIndex) ?? 0;
    const retained = footnoteLayoutsByPage.get(pageIndex) ?? [];
    const retainedAdvancePt = retained[0]?.pageArea?.heightPt
      ?? retained.reduce((sum, note) => sum + note.advancePt, 0);
    if (reservePt !== retainedAdvancePt) {
      throw new LayoutInvariantError(
        'INVALID_GEOMETRY',
        `Page ${pageIndex} footnote reserve ${reservePt} does not equal retained advance ${retainedAdvancePt}`,
      );
    }
  }
  flushAnchorInputs();
  const result = paginationPassResult(
    state,
    owners,
    session,
    allocations,
    footnoteReserveByPage,
    footnoteLayoutsByPage,
    footnoteHostShiftsByPage,
    anchorInputs,
    serializedAnchorInputs,
    frameObservations,
    frameAnchorObservations,
    endnoteLayoutsByPage,
    openedStoryDrawings,
  );
  return canRecoverOnPage ? Object.freeze({ ...result, balances }) : result;
}

type BandTranslation = Readonly<{ xPt: number; yPt: number }>;

/** Top of every header/footer story container (`bounds.yPt` of the page
 * story requests below): the story's flow origin before its band. */
const HEADER_STORY_FLOW_ORIGIN_PT = 0;

/**
 * `word-header-footer-displayed-extent`: keeps the leading flow lines of a
 * header or footer story whose line box (without its paragraph's space
 * after) ends within `extentPt` of its flow top, and drops the rest whole. A
 * paragraph is cut between lines; whatever follows
 * the cut is dropped, with the drawings and fields its lines carry (as
 * Word). Only stories of plain blocks are cut ({@link plainStoryBlock}); the
 * others are unmeasured and shown whole. The kept story ends at
 * its last kept block's flow bottom, so a whole kept paragraph still counts
 * its space after (a footer is placed by it, as Word).
 */
function truncateStoryToDisplayedExtent(story: StoryLayout, extentPt: number): StoryLayout {
  // Only the measured shape is cut: plain paragraphs and plain tables in
  // ordinary flow. Any other story (frames, page-owned or anchored table
  // hosts, positioned nested tables, wrap exclusions, a band-dependent
  // story) is shown whole, as before the rule, so its band is solved from
  // exactly the same inputs.
  // A story that fits (its whole advance within the extent) is never cut:
  // return before the eligibility walk over table descendants.
  if (story.advancePt <= extentPt + 1e-6) return story;
  if (story.bandDependent || story.pagePlacedFrames || !story.blocks.every(plainStoryBlock)) return story;
  const topPt = story.flowBounds.yPt;
  const limitPt = topPt + extentPt;
  const lastLineBottomPt = (block: PaintNode): number => {
    if (block.kind === 'paragraph' && block.lines.length > 0) {
      const line = block.lines.at(-1)!.bounds;
      return line.yPt + line.heightPt;
    }
    return block.flowBounds.yPt + block.flowBounds.heightPt;
  };
  if (story.blocks.every((block) => lastLineBottomPt(block) <= limitPt + 1e-6)) return story;
  const kept: PaintNode[] = [];
  let bottomPt = topPt;
  let cut = false;
  for (const block of story.blocks) {
    if (cut) continue;
    if (lastLineBottomPt(block) <= limitPt + 1e-6) {
      kept.push(block);
      // The story ends at its last kept block (a paragraph's advance
      // carries its space after, its flow box does not); an earlier
      // block's advance may hold space after that contextual spacing
      // suppressed, so it never sets the end.
      bottomPt = block.flowBounds.yPt + Math.max(block.flowBounds.heightPt, block.advancePt);
      continue;
    }
    cut = true;
    if (block.kind === 'table') {
      // Word cuts a straddling table between rows (measured), but a cut
      // table needs the page-split fragment border pipeline: such a story is
      // shown whole, as before this rule. A table wholly past the cutoff is
      // dropped with what follows.
      if (block.flowBounds.yPt < limitPt - 1e-6) return story;
      continue;
    }
    if (block.kind !== 'paragraph') continue;
    let lineEnd = 0;
    while (lineEnd < block.lines.length) {
      const line = block.lines[lineEnd]!.bounds;
      if (line.yPt + line.heightPt > limitPt + 1e-6) break;
      lineEnd += 1;
    }
    // The story's first line stays even when it alone is taller than the
    // extent (library choice: a single tall line, such as a large inline
    // object, is unmeasured).
    if (lineEnd === 0 && kept.length > 0) continue;
    lineEnd = Math.max(lineEnd, Math.min(1, block.lines.length));
    if (lineEnd === 0) continue;
    if (lineEnd === block.lines.length) {
      // Every line is kept (a story's oversized only line): the paragraph
      // stays intact, with its space after and bottom border.
      kept.push(block);
      bottomPt = block.flowBounds.yPt + Math.max(block.flowBounds.heightPt, block.advancePt);
      continue;
    }
    const lastLine = block.lines[lineEnd - 1]!.bounds;
    kept.push(sliceParagraphLayout(block, engineContinuation({
      lineStart: 0, lineEnd, continuesFromPrevious: false, continuesOnNext: true,
    })));
    bottomPt = lastLine.yPt + lastLine.heightPt;
  }
  const flowBounds = Object.freeze({ ...story.flowBounds, heightPt: bottomPt - topPt });
  return Object.freeze({
    ...story,
    blocks: Object.freeze(kept),
    flowBounds,
    inkBounds: Object.freeze(unionLayoutRects(kept.map((block) => block.inkBounds)) ?? flowBounds),
    advancePt: bottomPt - topPt,
  });
}

/** A paragraph or table of the shape the displayed-extent controls measured:
 * ordinary flow, no wrap exclusion, no frame or owner host, and (in a table)
 * no positioned nested table or floating drawing a cell owns. Anchored
 * drawings without wrap in a story paragraph are measured (dropped with
 * their line). */
function plainStoryBlock(block: PaintNode): boolean {
  if (!block.ordinaryFlow) return false;
  if (block.kind === 'paragraph') {
    return block.pagePlacedStoryFrame !== true && block.exclusions.length === 0
      && (block.anchorFrames?.length ?? 0) === 0;
  }
  if (block.kind !== 'table') return false;
  if (block.cellOwnerHost || block.ownerHostPageAxes || (block.floatingTables?.length ?? 0) > 0
    || (block.resolvedFloatingTables?.length ?? 0) > 0) return false;
  return block.rows.every((row) => row.cells.every((cell) => cell.blocks.every(({ layout }) => (
    layout.kind === 'table'
      ? plainStoryBlock(layout)
      : layout.exclusions.length === 0 && layout.drawings.length === 0 && layout.textBoxes.length === 0
        && (layout.anchorFrames?.length ?? 0) === 0
  ))));
}

/**
 * A header or footer story and the band translation that places it: the
 * header's flow top (a band-dependent header's flow origin) at
 * headerDistance, the footer's flow end at footerDistance above the page
 * bottom. A band-dependent story (StoryLayout.bandDependent: a page- or
 * margin-anchored root cell-owner host or header/footer frame paragraph, positioned
 * tables of its tables, or a text box holding such content) places that
 * content on the page through the translation it is given, and a footer's
 * translation depends on its extent, so such a story is
 * laid out again until it is laid out with exactly the translation it
 * receives (bounded; a cycle or exhaustion fails closed). Any other story is
 * laid out once, unchanged.
 *
 * The translation moves along y only, so its fixed point is a root of one
 * scalar residual, which {@link solveExactTranslation} brackets and narrows,
 * still accepting only an exact pass. A residual that changes sign by a jump
 * alone (e.g. a host whose notBeside/none exclusion starts to displace a
 * following story paragraph exactly where the band would place it clear)
 * has no fixed point and fails closed.
 *
 * A footer holding page- or margin-anchored frame paragraphs
 * (StoryLayout.pagePlacedFrames) takes its band, and its body reserve
 * (`extentPt`), from its layout without those frames' wrap exclusions; the
 * accepted layout is laid out once more with that band and the wraps
 * (WORD_FOOTER_PAGE_FRAME_FIXED_BAND). Text a frame pushes down then extends
 * below the footer distance instead of moving the band. A footer whose
 * positioned tables depend on the page takes its band in the same way
 * (WORD_HEADER_FOOTER_POSITIONED_TABLE). Every other story's
 * `extentPt` is its own advance.
 *
 * A footer whose text wraps around a drawing placed on the page is not solved:
 * it is laid out from the edge of the bottom margin, where it reaches past the
 * margin once more from the end that this gives the body, and then in the band
 * of the last of these (WORD_HEADER_ANCHOR_WRAP). The last layout is left out
 * where only the body reserve is asked for.
 *
 * Only a story laid out with its band knows that a drawing following its text
 * crosses the page bottom (WORD_WRAPPING_FLOAT_PAGE_BOTTOM_RISE). Where one
 * does, the story keeps its band and is laid out once more with it. The body
 * wraps around the drawings of this layout and the page paints it.
 *
 * Likewise the lines before the paragraph that places a drawing over them are
 * laid out before the drawing (WORD_HEADER_ANCHOR_WRAP). Each layout of such a
 * story is repeated once with these drawings settled where it placed them.
 */
type BandStoryRequest = Pick<
  StoryLayoutAcquisitionInput, 'bandTranslationPt' | 'pagePlacedFrameWrap' | 'settledDrawings'
> & Partial<Pick<StoryLayoutAcquisitionInput, 'section'>>;

/** Footers found to wrap around such a drawing: their later pages are laid out
 * from the margin edge at once. */
const footersAroundDrawings = new WeakSet<SourceRef>();

function layoutBandStory(
  layoutWith: (request: BandStoryRequest) => StoryLayout,
  kind: 'header' | 'footer',
  section: StoryLayoutAcquisitionInput['section'],
  /** Absent for a page story that is no header or footer. */
  displayedExtentMode?: HeaderFooterDisplayedExtentMode,
  /** `reserveOnly`: `story` is asked only for its tables. */
  footer?: Readonly<{ source: SourceRef; reserveOnly?: true }>,
): Readonly<{ story: StoryLayout; translation: BandTranslation; extentPt: number }> {
  const { geometry } = section;
  const layoutStory = (
    bandTranslationPt?: BandTranslation, pagePlacedFrameWrap?: false, marginBottom = geometry.marginBottom,
  ): StoryLayout => {
    const request: BandStoryRequest = {
      ...(marginBottom !== geometry.marginBottom ? { section: { ...section, geometry: { ...geometry, marginBottom } } } : {}),
      ...(bandTranslationPt ? { bandTranslationPt } : {}),
      ...(pagePlacedFrameWrap === false ? { pagePlacedFrameWrap } : {}),
    };
    const story = layoutWith(request);
    const settled = displayedExtentMode !== 'mode15' ? [] : hostDrawingsOverEarlierLines(story.blocks.filter(
      (block): block is ParagraphLayout => block.kind === 'paragraph' && block.ordinaryFlow,
    ), false);
    return settled.length === 0 ? story : layoutWith({
      ...request,
      settledDrawings: settled.map(({ occurrenceId, carry }) => ({
        ...carriedFloatRect(carry), anchorOccurrenceId: occurrenceId, acquisitionOccurrenceId: occurrenceId,
      })),
    });
  };
  if (kind === 'footer') {
    // A footer without page-placed frames acquires this as its ordinary
    // unbanded layout (production-body-layout.ts acquireBodyStoryLayout).
    const from = (heightPt: number): BandTranslation => Object.freeze({
      xPt: 0, yPt: geometry.pageHeight - heightPt - HEADER_STORY_FLOW_ORIGIN_PT,
    });
    const fromMarginEdge = () => layoutStory(from(Math.abs(geometry.marginBottom)), false);
    const known = footer && footersAroundDrawings.has(footer.source) ? fromMarginEdge() : undefined;
    const unwrapped = known?.pagePlacedDrawings ? known : layoutStory(undefined, false);
    if (unwrapped.pagePlacedDrawings) {
      if (footer) footersAroundDrawings.add(footer.source);
      const first = known ?? fromMarginEdge();
      const extentPt = first.advancePt;
      const reservePt = headerFooterOverflowReservePt(extentPt, geometry.marginBottom, geometry.footerDistance);
      const marginBottom = geometry.marginBottom + reservePt;
      const placedPt = reservePt === 0 ? extentPt : layoutStory(from(marginBottom), false, marginBottom).advancePt;
      const translation = from(geometry.footerDistance + placedPt);
      const story = footer?.reserveOnly && first.blocks.every((block) => block.kind === 'paragraph')
        ? first : layoutStory(translation, undefined, marginBottom);
      return { story, translation, extentPt };
    }
    if (unwrapped.pagePlacedFrames) {
      const { story: banded, translation } = solveBandStory(
        (band) => (band ? layoutStory(band, false) : unwrapped), kind, geometry,
      );
      return { story: layoutStory(translation), translation, extentPt: banded.advancePt };
    }
  }
  const { story, translation } = solveBandStory(layoutStory, kind, geometry);
  const crosses = !story.bandDependent && story.blocks.some((block) => block.kind === 'paragraph'
    && block.anchorFrames?.some((frame) => frame.status === 'resolved' && frame.geometry.wrap.kind !== 'none'
      && anchorAxisOwnership(frame, 'vertical') === 'host'
      && frame.geometry.objectFrame.yPt + frame.geometry.objectFrame.heightPt
        + frame.geometry.parentEffectExtent.bottomPt + translation.yPt > geometry.pageHeight));
  return { story: crosses ? layoutStory(translation) : story, translation, extentPt: story.advancePt };
}

function pageStorySource(kind: 'header' | 'footer', { owner, firstPageOfSection, pageNumber }: PageStoryContext): SourceRef | null {
  return selectedHeaderFooterStory(kind === 'header' ? owner.headers : owner.footers, {
    titlePage: owner.titlePage,
    firstPageOfSection,
    evenAndOddHeaders: owner.evenAndOddHeaders,
    displayPageNumber: pageNumber.displayNumber,
  });
}

/** Whether headerDrawingExclusions can find a drawing in the page's header. */
function headerHasWrappedDrawing(services: LayoutServices, context: PageStoryContext): boolean {
  const source = pageStorySource('header', context);
  return source !== null && layoutSourceStoreOf(services)?.blocks.storyRoot(source).some((block) => (
    block.type === 'paragraph' && block.runs.some((run) => 'anchorAcquisitionInput' in run
      && run.anchorAcquisitionInput !== undefined && run.anchorAcquisitionInput.wrap.kind !== 'none'))) === true;
}

/** WORD_HEADER_ANCHOR_WRAP: the wrapped drawings of a header that reach the
 * body, `interval` of the page. */
function headerDrawingExclusions(
  story: StoryLayout, bandYPt: number, interval: Readonly<{ blockStartPt: number; blockEndPt: number }>,
): readonly PageStoryDrawingExclusion[] {
  return story.blocks.flatMap((block) => (block.kind !== 'paragraph' ? [] : block.anchorFrames ?? [])
    .flatMap((frame): PageStoryDrawingExclusion[] => {
      if (frame.status !== 'resolved') return [];
      const { wrap, wrap: { kind }, wrapBounds, objectFrame } = frame.geometry;
      if (kind === 'none' || !wrapBounds) return [];
      const yPt = anchorAxisOwnership(frame, 'vertical') === 'page' ? 0 : bandYPt;
      const exclusionBounds = { ...wrapBounds, yPt: wrapBounds.yPt + yPt };
      return exclusionBounds.yPt < interval.blockEndPt && exclusionBounds.yPt + exclusionBounds.heightPt > interval.blockStartPt ? [{
        kind: 'shape', occurrenceId: frame.occurrenceId, exclusionId: frame.occurrenceId,
        bounds: { ...objectFrame, yPt: objectFrame.yPt + yPt }, exclusionBounds,
        wrap: kind, wrapSide: wrap.side ?? 'bothSides',
        ...(wrap.polygon ? { wrapPolygon: wrap.polygon.points.map((point) => ({ ...point, yPt: point.yPt + yPt })) } : {}),
      }] : [];
    }));
}

function solveBandStory(
  layoutStory: (band?: BandTranslation) => StoryLayout,
  kind: 'header' | 'footer',
  geometry: Readonly<{ pageHeight: number; headerDistance: number; footerDistance: number }>,
): Readonly<{ story: StoryLayout; translation: BandTranslation }> {
  // A band-dependent header places its flow origin (the story container's
  // top, HEADER_STORY_FLOW_ORIGIN_PT) at headerDistance: content its
  // page-placed content pushes down (a table below a page-anchored frame's
  // exclusion, stated through the inverse of this band) stays pushed on the
  // page instead of moving the band with it, which would leave the band no
  // fixed point. Other stories keep their first block's flow top.
  const flowTopOf = (story: StoryLayout): number => kind === 'header' && story.bandDependent
    ? Math.min(story.flowBounds.yPt, HEADER_STORY_FLOW_ORIGIN_PT)
    : story.flowBounds.yPt;
  const translationOf = (story: StoryLayout): BandTranslation => Object.freeze({
    xPt: 0,
    yPt: (kind === 'header'
      ? geometry.headerDistance
      : geometry.pageHeight - geometry.footerDistance - story.advancePt) - flowTopOf(story),
  });
  const unbanded = layoutStory();
  if (!unbanded.bandDependent) {
    return { story: unbanded, translation: translationOf(unbanded) };
  }
  try {
    // The limit is a resource guard only (evaluations); exact equality of the
    // translation a pass was laid out with and the one it implies accepts.
    return solveExactTranslation(translationOf(unbanded).yPt, (yPt) => {
      const story = layoutStory(Object.freeze({ xPt: 0, yPt }));
      const translation = translationOf(story);
      return { value: { story, translation }, implied: translation.yPt };
    }, 16);
  } catch (error) {
    if (error instanceof ExactConvergenceError) {
      throw new LayoutInvariantError(
        'NON_CONVERGENCE',
        `${kind} band translation did not converge (${error.reason}; ${error.states.length} states)`,
      );
    }
    throw error;
  }
}

/**
 * The composed position of a page's footnotes. ECMA-376 17.11.21 / 17.18.34:
 * pageBottom notes use the physical page's reserved body edge (earlier
 * continuous regions end inside the body and must not pull the page-wide
 * note band into preceding text); notes stack upward from it in document
 * order. `topsPt` is each note's page-final flow top.
 */
/** Inputs of a second attempt, laid out with `withoutFloatMoves`. */
const bodiesWithoutFloatMoves = new WeakSet<BodyLayoutInput>();
/** Whether footnotes keep above footer tables that leave them no room
 * (WORD_BODY_TABLE_AT_STORY_TABLE (4)). */
function liftsFootnotes(input: BodyLayoutInput): boolean {
  const attempt = bodiesAtStoryTables.get(input);
  return (input.compat ?? DEFAULT_DOCX_COMPAT_PROFILE).headerFooterTextWrapsTables
    && attempt !== 'notes-over' && attempt !== 'ignored';
}
/** The widest inline range of `column` that no box of `boxes` covers. */
function widestFreeSpan(boxes: readonly LayoutRect[], column: FootnoteInlineSpan): FootnoteInlineSpan {
  const endPt = column.xPt + column.widthPt;
  let fromPt = column.xPt;
  let widest = { xPt: column.xPt, widthPt: 0 };
  for (const box of [...boxes].sort((a, b) => a.xPt - b.xPt).concat({ xPt: endPt, yPt: 0, widthPt: 0, heightPt: 0 })) {
    const widthPt = Math.min(box.xPt, endPt) - fromPt;
    if (widthPt > widest.widthPt) widest = { xPt: fromPt, widthPt };
    fromPt = Math.max(fromPt, box.xPt + box.widthPt);
  }
  return widest;
}
const sessionNotePolicies = new WeakMap<BodyLayoutSession, NoteOverflowPolicy>();
const sessionBeneathTextSections = new WeakMap<BodyLayoutSession, ReadonlySet<string>>();
/** The footnote position that applies in each section occurrence. */
const sessionFootnotePositions = new WeakMap<BodyLayoutSession, ReadonlyMap<string, string>>();
/** Sessions that kept beneathText footnotes in per-column bands at the page
 * bottom (not laid out beneath the text). */
const beneathTextColumnBandFallbacks = new WeakSet<BodyLayoutSession>();

/** WORD_FOOTNOTE_BENEATH_TEXT: whether the page's footnotes follow its text
 * (the section of the page's last region places them). */
function footnotesBeneathText(page: LayoutPage, session: BodyLayoutSession): boolean {
  const region = page.sectionRegions.at(-1);
  return region !== undefined && sessionBeneathTextSections.get(session)?.has(region.sectionOccurrenceId) === true;
}

function footnoteStack(
  page: LayoutPage,
  notes: readonly NoteLayout[],
  policy?: NoteOverflowPolicy,
  beneathText = false,
  /** The page's endnotes: document-end text that beneathText footnotes follow. */
  endnotes: readonly NoteLayout[] = [],
): Readonly<{ advancePt: number; targetTopPt: number; topsPt: readonly number[] }> {
  // ECMA-376 §17.11.21 defaults footnotes to the current page's bottom.
  const blockEndPt = page.sectionRegions.at(-1)?.blockEndPt
    ?? Math.max(
      0,
      page.section.geometry.pageHeight - Math.abs(page.section.geometry.marginBottom),
    );
  const canOverflow = (members: readonly NoteLayout[]) => policy?.allows('footnote', members.map(note => note.source.storyInstance)) === true;
  // Content-retention policy mirrors an indivisible body block: an over-tall
  // note starts after retained body content and overflows the bottom, never
  // moves its head above the page. Ordinary fitting bands remain bottom-aligned.
  // WORD_FOOTNOTE_COVERED_PAGE_BOTTOM: no band to start in below the header.
  const region = page.sectionRegions.at(-1);
  // The band of a column is kept below the content of that column only: a
  // table of another column that reaches over this one gives it no room.
  const columnOfBand = new Map<string, string>(page.sectionRegions.flatMap((owner) => owner.section.columns.map((_, index) => [
    `notes:page:${page.pageIndex}:band:${owner.id}:${index}`, bodyFlowDomainId(page.pageIndex, owner.id, index),
  ] as const)));
  const contentTopPt = (members: readonly NoteLayout[]): number => Math.max(
    region && region.blockStartPt < region.blockEndPt
      ? region.blockStartPt : Math.abs(page.section.geometry.marginTop),
    ...page.layers.body.filter(node => node.ordinaryFlow && members.some(note =>
      (columnOfBand.get(note.flowDomainId) ?? node.flowDomainId) === node.flowDomainId
      && node.flowBounds.xPt < note.flowBounds.xPt + note.flowBounds.widthPt
      && note.flowBounds.xPt < node.flowBounds.xPt + node.flowBounds.widthPt))
      .map(node => Math.max(node.flowBounds.yPt + node.flowBounds.heightPt,
        node.flowBounds.heightPt === 0 ? node.inkBounds.yPt + node.inkBounds.heightPt : 0)),
  );
  // WORD_FOOTNOTE_BENEATH_TEXT: beneath the deepest body content of the
  // page, across its columns.
  const bodyBottomPt = (): number => Math.max(
    page.sectionRegions.at(-1)?.blockStartPt ?? Math.abs(page.section.geometry.marginTop),
    ...page.layers.body.filter(node => node.ordinaryFlow)
      .map(node => Math.max(node.flowBounds.yPt + node.flowBounds.heightPt,
        node.flowBounds.heightPt === 0 ? node.inkBounds.yPt + node.inkBounds.heightPt : 0)),
    ...endnotes.map(note => note.flowBounds.yPt + note.flowBounds.heightPt),
  );
  if (notes.some(note => note.pageArea !== undefined)) {
    const heightPt = notes[0]!.pageArea!.heightPt;
    if (!notes.every(note => note.pageArea?.heightPt === heightPt)) {
      throw new Error('A page-wide note area must own one common reserve');
    }
    const targetTopPt = beneathText ? bodyBottomPt()
      : canOverflow(notes)
        ? Math.max(contentTopPt(notes), blockEndPt - heightPt) : blockEndPt - heightPt;
    return { advancePt: heightPt, targetTopPt,
      topsPt: Object.freeze(notes.map(note => targetTopPt + note.pageArea!.offsetPt)),
    };
  }
  // Each note band (its container, WORD_PER_COLUMN_FOOTNOTE_BANDS) stacks on
  // its own from the body bottom; a page band carries every column band.
  const bands = new Map<string, number[]>();
  notes.forEach((note, index) => {
    const members = bands.get(note.flowDomainId);
    if (members) members.push(index);
    else bands.set(note.flowDomainId, [index]);
  });
  const pageBand = [...bands.keys()].find((band) => !band.includes(':band:'));
  const pageStack = new NoteStack();
  (pageBand === undefined ? [] : bands.get(pageBand)!).forEach((index) => (
    pageStack.append(notes[index]!.advancePt)));
  const pageTopPt = beneathText && pageBand !== undefined ? bodyBottomPt()
    : canOverflow(pageBand === undefined ? [] : bands.get(pageBand)!.map(i => notes[i]!))
      ? Math.max(contentTopPt(pageBand === undefined ? [] : bands.get(pageBand)!.map(i => notes[i]!)),
        blockEndPt - pageStack.advancePt) : blockEndPt - pageStack.advancePt;
  const topsPt = new Array<number>(notes.length);
  let targetTopPt = pageTopPt;
  for (const [band, members] of bands) {
    const isPageBand = band === pageBand;
    const stack = isPageBand ? pageStack : new NoteStack();
    if (!isPageBand) members.forEach((index) => stack.append(notes[index]!.advancePt));
    const bottomPt = isPageBand ? blockEndPt : pageTopPt;
    const topPt = isPageBand && beneathText ? pageTopPt
      : canOverflow(members.map(i => notes[i]!))
        ? Math.max(contentTopPt(members.map(i => notes[i]!)), bottomPt - stack.advancePt) : bottomPt - stack.advancePt;
    targetTopPt = Math.min(targetTopPt, topPt);
    members.forEach((index, order) => { topsPt[index] = stack.topAt(topPt, order); });
  }
  const advancePt = bands.size === 1 && pageBand !== undefined
    ? pageStack.advancePt
    : blockEndPt - targetTopPt;
  return { advancePt, targetTopPt, topsPt };
}

/**
 * Footnote band plan (library policy): the page-final flow top of each
 * footnote whose story is band dependent (StoryLayout.bandDependent: its
 * tables hold §17.4.57 positioned tables, or text boxes whose stories hold
 * them; note roots elect no cell-owner carrier, table-owner-runs.ts
 * tableRowsElectCarriers). A footnote is
 * laid out when its reference is admitted, before later references on the
 * page fix the stack, so its page position is known only once the page is
 * composed. The reserve convergence carries this observation to the next
 * pass, which lays the note out with exactly that band, and accepts only an
 * exact fixed point (a pass composing every such note where it was laid out
 * for); a cycle or exhaustion fails closed there. Vertical pages keep the
 * plan too (composed tops are logical-frame positions), although they keep
 * no header/footer reserve.
 *
 * A continued tail is projected from its whole-note acquisition by its
 * source cut (FootnotePartition.hostShiftPt), so its content reaches the
 * page through the composed top and that shift together. The plan is that
 * sum, keyed by band and note together because a continuation can share a
 * physical page with its head: the acquisition's flow top, the band its next
 * acquisition is given. A box story in the tail then resolves its page
 * frames through the translation its anchor paragraph finally receives, so a
 * §17.4.57 page-anchored table in it lands on the authored page frame while
 * its text-anchored content follows the paragraph.
 */
function footnoteBandPlan(
  page: LayoutPage,
  notes: readonly NoteLayout[],
  hostShifts: ReadonlyMap<string, number> | undefined,
  policy?: NoteOverflowPolicy,
  beneathText = false,
  endnotes: readonly NoteLayout[] = [],
): Readonly<Record<string, number>> | undefined {
  if (!notes.some((note) => note.story.bandDependent)) return undefined;
  const { topsPt } = footnoteStack(page, notes, policy, beneathText, endnotes);
  // ast-grep-ignore: no-plain-object-string-map -- keys are library-generated note band keys.
  const plan: Record<string, number> = {};
  notes.forEach((note, index) => {
    const key = noteBandKey(note.flowDomainId, note.source.storyInstance);
    if (note.story.bandDependent) plan[key] = topsPt[index]! + (hostShifts?.get(key) ?? 0);
  });
  return Object.freeze(plan);
}

/** ECMA-376 §17.6.11: page opening and final reserve observation use the same
 * selected story, band solve and signed-margin overflow rule. Unknown NUMPAGES
 * remains a pass input; on-demand measurement does not bypass exact convergence. */
function measurePageHeaderFooterReserve(
  session: BodyLayoutSession,
  context: PageStoryContext,
  displayedExtentMode: HeaderFooterDisplayedExtentMode,
  /** Where footnotes keep above footer tables: whether to only measure the
   * lift or to end the body of this page there. */
  noteLift?: 'measure' | 'apply',
  /** STYLEREF texts of this page (reference-fields.ts). */
  references?: ReferenceResults,
): HeaderFooterReserve {
  const { owner, pageIndex, pageNumber } = context;
  // Vertical stories paint in physical page space; their overflow must not
  // charge the logical body interval. Use the resolved frame, including native
  // flow facts, rather than the text-direction token alone.
  if (sectionWritingMode(context.section) !== 'horizontal-tb') return { top: 0, bottom: 0 };
  const section = headerFooterStorySection(owner, pageIndex, context.section);
  const inlineExtentPt = Math.max(
    0,
    section.geometry.pageWidth
      - Math.abs(section.geometry.marginLeft)
      - Math.abs(section.geometry.marginRight),
  );
  const measure = (kind: 'header' | 'footer') => {
    const source = pageStorySource(kind, context);
    if (source === null) return { extentPt: 0, tables: [], story: null, bandYPt: 0 };
    const layoutStory = session.layoutStory;
    if (!layoutStory) {
      throw new Error('Header/footer story layout requires a story-capable layout session');
    }
    // The reserve measures the story exactly as composition lays it out. An
    // earlier or omitted compatibility mode reserves only the part the page
    // shows (word-header-footer-displayed-extent), cut exactly as
    // composePageStories cuts it; mode 15 reserves the whole story.
    const displayedExtentPt = headerFooterReservesDisplayedPart(displayedExtentMode)
      ? headerFooterDisplayedExtentPt(section.geometry.pageHeight, displayedExtentMode)
      : Number.POSITIVE_INFINITY;
    const { story, translation, extentPt } = layoutBandStory((request) => truncateStoryToDisplayedExtent(layoutStory({
      source,
      pageStoryOwner: owner.sectionOccurrenceId,
      pageIndex,
      pageNumber: { displayNumber: pageNumber.displayNumber, format: pageNumber.format },
      section,
      container: {
        id: `story:${kind}:page:${pageIndex}`,
        kind,
        // ECMA-376 §17.10 sets no limit on a header or footer's extent. The
        // story keeps all of its content even past the page edge. In
        // compatibility mode 15 its whole extent is the body reserve
        // (§17.6.11; an earlier mode reserves only the shown lines, above),
        // so a story taller than the body area leaves an empty body interval
        // (reservedBodyInterval).
        // Pagination then places one paragraph line per page at that
        // interval's start. Public specimen docx-095 and its Windows and Mac
        // references show this: the body below the header, or at the top
        // margin under a tall footer, one line per page. A body table there
        // is placed one whole row per page. That is library policy
        // (#2443, LIBRARY_OVER_PAGE_TABLE_CELL_UNIT_CLIP); no Word control
        // covers a table here yet.
        capacity: 'unbounded',
        bounds: {
          xPt: Math.abs(section.geometry.marginLeft),
          yPt: HEADER_STORY_FLOW_ORIGIN_PT,
          widthPt: inlineExtentPt,
          heightPt: section.geometry.pageHeight,
        },
      },
      ...request,
      ...(references ? { references } : {}),
    }), displayedExtentPt), kind, section, displayedExtentMode, { source, reserveOnly: true });
    return {
      extentPt: kind === 'header' ? headerStoryBodyReserveExtentPt(story) : extentPt,
      story,
      bandYPt: translation.yPt,
      tables: story.blocks.flatMap((block): PageStoryTableExclusion[] => {
        if (block.kind !== 'table' || !block.storyPositioned) return [];
        const table = translateTableLayout(block, translation);
        return [Object.freeze({
          id: table.id,
          bounds: Object.freeze({ ...table.flowBounds }),
          exclusionBounds: Object.freeze({ ...table.storyPositioned!.exclusionBounds }),
          overlap: table.storyPositioned!.overlap,
        })];
      }),
    };
  };
  const header = measure('header');
  const footer = measure('footer');
  const reserve = {
    top: headerFooterOverflowReservePt(
      header.extentPt,
      section.geometry.marginTop,
      section.geometry.headerDistance,
    ),
    bottom: headerFooterOverflowReservePt(
      footer.extentPt,
      section.geometry.marginBottom,
      section.geometry.footerDistance,
    ),
  };
  // Only a table that reaches the body interval costs the body another pass.
  const interval = reservedBodyInterval(section.geometry, reserve);
  const drawingExclusions = header.story ? headerDrawingExclusions(header.story, header.bandYPt, interval) : [];
  const tableExclusions = [...header.tables, ...footer.tables].filter(({ exclusionBounds }) => (
    exclusionBounds.yPt < interval.blockEndPt
    && exclusionBounds.yPt + exclusionBounds.heightPt > interval.blockStartPt
  ));
  // WORD_BODY_TABLE_AT_STORY_TABLE (4): where the footer tables over the end
  // of the body leave no room beside them, the body of a page with footnotes
  // ends at their top, so the notes stand above them.
  const leastRoomPt = section.grid.kind === 'none'
    ? WORD_UPRIGHT_TABLE_LEAST_ROOM_BELOW_NO_GRID_PT : WORD_UPRIGHT_TABLE_LEAST_ROOM_BELOW_PT;
  let endPt = interval.blockEndPt;
  for (let moved = noteLift !== undefined; moved;) {
    moved = false;
    const covering = footer.tables.map(({ exclusionBounds }) => exclusionBounds)
      .filter((bounds) => bounds.yPt < endPt && bounds.yPt + bounds.heightPt >= endPt);
    const { widthPt: roomPt } = widestFreeSpan(covering,
      { xPt: Math.abs(section.geometry.marginLeft), widthPt: inlineExtentPt });
    if (covering.length === 0 || roomPt >= leastRoomPt) break;
    endPt = Math.max(...covering.map((bounds) => bounds.yPt));
    moved = true;
  }
  if (endPt <= interval.blockStartPt) endPt = interval.blockEndPt;
  return Object.freeze({
    ...reserve,
    bottom: reserve.bottom + (noteLift === 'apply' ? interval.blockEndPt - endPt : 0),
    ...(endPt < interval.blockEndPt ? { noteLift: { extentPt: interval.blockEndPt - endPt, applied: noteLift === 'apply' } } : {}),
    ...(tableExclusions.length === 0 ? {} : { tableExclusions: Object.freeze(tableExclusions) }),
    ...(drawingExclusions.length === 0 ? {} : { drawingExclusions: Object.freeze(drawingExclusions) }),
  });
}

function headerFooterReserves(
  pass: BodyPaginationPassResult,
  displayedExtentMode: HeaderFooterDisplayedExtentMode,
  /** The pages that had footnotes in any pass so far, where notes keep above
   * footer tables. A page stays in it, so that a note which the shorter body
   * moves on does not come back. */
  notePages?: Set<number>,
  references?: readonly ReferenceResults[],
): readonly HeaderFooterReserve[] {
  return Object.freeze(pass.layout.pages.map((page, pageIndex) => {
    if (page.parityBlank) return Object.freeze({ top: 0, bottom: 0 });
    // A footnote's composed top is its page position in the section's logical
    // frame in every writing mode (composePageStories stacks it there).
    const footnoteTopsPt = footnoteBandPlan(
      page,
      pass.footnoteLayoutsByPage.get(page.pageIndex) ?? [],
      pass.footnoteHostShiftsByPage.get(page.pageIndex),
      sessionNotePolicies.get(pass.session),
      footnotesBeneathText(page, pass.session),
      pass.endnoteLayoutsByPage.get(page.pageIndex) ?? [],
    );
    const context = pass.pageStoryContexts[pageIndex]!;
    if (notePages && (pass.footnoteLayoutsByPage.get(page.pageIndex)?.length ?? 0) > 0) notePages.add(pageIndex);
    return Object.freeze({
      ...measurePageHeaderFooterReserve(pass.session, context, displayedExtentMode,
        notePages && (notePages.has(pageIndex) ? 'apply' : 'measure'), storyReferencesOf(references, pageIndex)),
      ...(footnoteTopsPt ? { footnoteTopsPt } : {}),
      observedPage: { owner: context.owner.sectionOccurrenceId,
        firstPageOfSection: context.firstPageOfSection,
        parityBlank: false, pageNumber: context.pageNumber,
        ...(context.firstContentPageIndex === undefined ? {}
          : { firstContentPageIndex: context.firstContentPageIndex }) },
    });
  }));
}

function composePageStories(
  layout: DocumentLayout,
  contexts: readonly PageStoryContext[],
  session: BodyLayoutSession,
  owners: ReadonlyMap<string, BodySectionLayoutInput>,
  footnotesByPage: ReadonlyMap<number, readonly NoteLayout[]>,
  endnotesByPage: ReadonlyMap<number, readonly NoteLayout[]>,
  pageObjects: BodyLayoutInput['pageObjects'] = undefined,
  backgroundStory: SourceRef | null = null,
  headerFooterDisplayedExtent: HeaderFooterDisplayedExtentMode = DEFAULT_DOCX_COMPAT_PROFILE.headerFooterDisplayedExtent,
  references?: readonly ReferenceResults[],
): DocumentLayout {
  const storyDiagnostics: LayoutDiagnostic[] = [];
  const pageObjectSources = new Map<number, SourceRef[]>();
  for (const object of pageObjects ?? []) {
    const sources = pageObjectSources.get(object.pageIndex) ?? [];
    sources.push(object.source);
    pageObjectSources.set(object.pageIndex, sources);
  }
  const visited = new WeakSet<object>();
  const pages = layout.pages.map((page, pageIndex) => {
    if (contexts[pageIndex]!.sectionBlank) return page;
    // An authored parity blank carries no stories, except a page object anchored
    // to it (LibreOffice draws it there).
    // Authored blanks also retain the §17.2.1 document background.
    if (page.parityBlank && !pageObjectSources.has(page.pageIndex) && backgroundStory === null) return page;
    const owner = owners.get(page.sectionOccurrenceId);
    if (!owner) throw new Error(`Unknown body section ${page.sectionOccurrenceId}`);
    if (!session.layoutStory) {
      const hasPageStories = Object.values(owner.headers).some((source) => source !== null)
        || Object.values(owner.footers).some((source) => source !== null)
        || (footnotesByPage.get(page.pageIndex)?.length ?? 0) > 0
        || (endnotesByPage.get(page.pageIndex)?.length ?? 0) > 0;
      if (!hasPageStories && !pageObjectSources.has(page.pageIndex) && backgroundStory === null) return page;
      throw new Error('Page-story composition requires a story-capable layout session');
    }
    const vertical = sectionWritingMode(page.section) !== 'horizontal-tb';
    const horizontalStorySection = vertical
      ? page.section
      : headerFooterStorySection(owner, page.pageIndex, page.section);
    // A vertical section's page stories are laid out in the upright physical
    // page, so they take the physical header/footer margins of the page
    // (`word-two-page-sheet-imposition`) after the frame conversion.
    const geometry = vertical
      // `word-vertical-section-physical-header-footer`
      ? Object.freeze({
          ...physicalSectionGeometry(page.section.geometry, sectionWritingMode(page.section)),
          ...effectiveHeaderFooterInlineMargins(owner.pageLayout, page.pageIndex),
        })
      : horizontalStorySection.geometry;
    const inlineStartPt = Math.abs(geometry.marginLeft);
    const inlineExtentPt = Math.max(
      0,
      geometry.pageWidth - Math.abs(geometry.marginLeft) - Math.abs(geometry.marginRight),
    );
    const coordinateSpace = vertical ? 'upright-physical' as const : 'section-logical' as const;
    // Upright physical page stories are horizontal, so a native section frame
    // does not carry into them.
    const { sectionFlow: _sectionFlow, ...pageSection } = page.section;
    const pageStorySection: DeepReadonly<SectionLayoutContext> = vertical
      ? Object.freeze({
          ...pageSection,
          geometry: Object.freeze({ ...geometry }),
          columns: Object.freeze([Object.freeze({
            xPt: inlineStartPt,
            wPt: inlineExtentPt,
          })]),
          textDirection: 'lrTb',
        })
      : horizontalStorySection;
    const sourceFor = (kind: 'header' | 'footer') => selectedHeaderFooterStory(
      kind === 'header' ? owner.headers : owner.footers,
      {
        titlePage: owner.titlePage,
        firstPageOfSection: isFirstSectionOwnedPage(layout.pages, pageIndex),
        evenAndOddHeaders: owner.evenAndOddHeaders,
        displayPageNumber: page.pageNumber.displayNumber,
      },
    );
    const acquire = (kind: 'header' | 'footer') => {
      const source = sourceFor(kind);
      if (source === null) return null;
      // As measurePageHeaderFooterReserve, the story is laid out unbounded
      // (§17.10), but the page shows only its lines within the displayed
      // extent of the document's compatibility mode; a footer is placed by
      // those lines.
      const displayedExtentPt = headerFooterDisplayedExtentPt(geometry.pageHeight, headerFooterDisplayedExtent);
      const { story, translation } = layoutBandStory((request) => truncateStoryToDisplayedExtent(session.layoutStory!({
        source,
        pageStoryOwner: owner.sectionOccurrenceId,
        pageIndex: page.pageIndex,
        pageNumber: { displayNumber: page.pageNumber.displayNumber, format: page.pageNumber.format },
        section: pageStorySection,
        container: {
          id: `story:${kind}:page:${page.pageIndex}`,
          kind,
          // As measurePageHeaderFooterReserve: unbounded, §17.10.
          capacity: 'unbounded',
          bounds: {
            xPt: inlineStartPt,
            yPt: HEADER_STORY_FLOW_ORIGIN_PT,
            widthPt: inlineExtentPt,
            heightPt: geometry.pageHeight,
          },
        },
        ...request,
        ...(references ? { references: storyReferencesOf(references, pageIndex)! } : {}),
      }), displayedExtentPt), kind, pageStorySection, headerFooterDisplayedExtent, { source });
      return translateStoryLayout(story, translation);
    };
    const header = page.parityBlank ? null : acquire('header');
    const footer = page.parityBlank ? null : acquire('footer');
    // ECMA-376 §17.2.1: the background drawings (page-anchored, page-sized,
    // behind text, unwrapped) are a page story laid out in the upright page
    // frame like a header, over the whole page box, and painted in the
    // page's `background` layer beneath every other story.
    const backgroundDomainId = `story:page-background:page:${page.pageIndex}`;
    const backgroundBounds = Object.freeze({
      xPt: 0, yPt: HEADER_STORY_FLOW_ORIGIN_PT, widthPt: geometry.pageWidth, heightPt: geometry.pageHeight,
    });
    const background = backgroundStory === null ? null : (() => {
      const { story, translation } = layoutBandStory((request) => session.layoutStory!({
        source: backgroundStory,
        pageStoryOwner: owner.sectionOccurrenceId,
        pageIndex: page.pageIndex,
        pageNumber: { displayNumber: page.pageNumber.displayNumber, format: page.pageNumber.format },
        section: pageStorySection,
        container: {
          id: backgroundDomainId,
          kind: 'header',
          // Only page-positioned drawings: a page-sized drawing must not
          // exhaust a band.
          capacity: 'unbounded',
          bounds: backgroundBounds,
        },
        ...request,
      }), 'header', pageStorySection);
      return translateStoryLayout(story, translation);
    })();
    // The page's producer page objects: a header-class page story whose
    // drawings are positioned on the page (their wrap was registered on the
    // body at the page's start). It is laid out in the body's own section
    // frame (as the prescan resolved its exclusions, vertical pages too) and
    // painted in the body stacking context, so its drawings order with body
    // text and body anchors as body page anchors do.
    // A parity blank page has no body region: its page objects (nothing to
    // wrap there) are laid out like the page's other stories, in the
    // upright page frame.
    const blankPageObjects = page.parityBlank;
    const bodyGeometry = blankPageObjects ? geometry : page.section.geometry;
    // The inline frame the prescan resolved the objects' exclusions in: the
    // page's opening body flow domain (its first column), so column- and
    // paragraph-relative positions paint where they wrap.
    const openingDomainId = page.sectionRegions[0]?.flowDomainIds[0];
    const openingDomain = blankPageObjects || openingDomainId === undefined
      ? undefined
      : page.flowDomains.find((domain) => domain.id === openingDomainId);
    const pageObjectBounds = Object.freeze({
      xPt: openingDomain ? openingDomain.logicalBounds.xPt : Math.abs(bodyGeometry.marginLeft),
      yPt: HEADER_STORY_FLOW_ORIGIN_PT,
      widthPt: openingDomain
        ? openingDomain.logicalBounds.widthPt
        : Math.max(0, bodyGeometry.pageWidth
          - Math.abs(bodyGeometry.marginLeft) - Math.abs(bodyGeometry.marginRight)),
      heightPt: bodyGeometry.pageHeight,
    });
    const pageObjectLayouts = (pageObjectSources.get(page.pageIndex) ?? []).map((source) => {
      const { story, translation } = layoutBandStory((request) => session.layoutStory!({
        source,
        pageStoryOwner: owner.sectionOccurrenceId,
        pageIndex: page.pageIndex,
        pageNumber: { displayNumber: page.pageNumber.displayNumber, format: page.pageNumber.format },
        section: blankPageObjects ? pageStorySection : page.section,
        container: {
          id: `story:${source.storyInstance}`,
          kind: 'header',
          // The story only carries page-positioned drawings; a drawing as
          // large as the page must not exhaust a band.
          capacity: 'unbounded',
          bounds: pageObjectBounds,
        },
        ...request,
      }), 'header', blankPageObjects ? pageStorySection : page.section);
      return Object.freeze({ id: `story:${source.storyInstance}`, story: translateStoryLayout(story, translation) });
    });
    const pageObjectNodes = pageObjectLayouts.flatMap(({ story }) => story.blocks);
    // The page objects' domains are in the body's section frame, as their
    // contents are; physical bounds through the page's own transform.
    const bodyRegion = blankPageObjects ? undefined : page.sectionRegions[0];
    const pageObjectDomains = pageObjectLayouts.map(({ id, story }) => {
      const logicalBounds = Object.freeze({
        xPt: pageObjectBounds.xPt,
        yPt: story.flowBounds.yPt,
        widthPt: pageObjectBounds.widthPt,
        heightPt: story.advancePt,
      });
      return Object.freeze({
        id,
        kind: 'header' as const,
        ...(bodyRegion ? { sectionRegionId: bodyRegion.id } : {}),
        logicalBounds,
        physicalBounds: bodyRegion
          ? Object.freeze(transformRect(bodyRegion.coordinateSpace.logicalToPhysical, logicalBounds))
          : logicalBounds,
      });
    });
    const retainedNotes = footnotesByPage.get(page.pageIndex) ?? [];
    const noteRegion = page.sectionRegions.at(-1);
    const beneathText = footnotesBeneathText(page, session);
    if (beneathText && retainedNotes.some((note) => note.flowDomainId.includes(':band:') && note.pageArea === undefined)) {
      beneathTextColumnBandFallbacks.add(session);
    }
    const noteStack = footnoteStack(page, retainedNotes, sessionNotePolicies.get(session), beneathText,
      endnotesByPage.get(page.pageIndex) ?? []);
    const noteAdvancePt = noteStack.advancePt;
    const noteTargetTopPt = noteStack.targetTopPt;
    const notes = [
      ...(endnotesByPage.get(page.pageIndex) ?? []),
      ...retainedNotes.map((note, index) => translateNoteLayout(note, {
        xPt: 0,
        yPt: noteStack.topsPt[index]! - note.flowBounds.yPt,
      })),
    ];
    const noteInlineStartPt = notes.length === 0
      ? 0
      : Math.min(...notes.map((note) => note.flowBounds.xPt));
    const noteInlineEndPt = notes.length === 0
      ? 0
      : Math.max(...notes.map((note) => note.flowBounds.xPt + note.flowBounds.widthPt));
    const noteLogicalBounds = Object.freeze({
      xPt: noteInlineStartPt,
      yPt: noteTargetTopPt,
      widthPt: noteInlineEndPt - noteInlineStartPt,
      heightPt: noteAdvancePt,
    });
    const notePhysicalBounds = noteRegion
      ? Object.freeze(transformRect(
          noteRegion.coordinateSpace.logicalToPhysical,
          noteLogicalBounds,
        ))
      : noteLogicalBounds;
    const storyDomains = [
      ...(background ? [Object.freeze({
        id: backgroundDomainId,
        kind: 'header' as const,
        logicalBounds: backgroundBounds,
        physicalBounds: backgroundBounds,
      })] : []),
      ...(header ? [Object.freeze({
        id: `story:header:page:${page.pageIndex}`,
        kind: 'header' as const,
        logicalBounds: Object.freeze({
          xPt: inlineStartPt,
          yPt: header.flowBounds.yPt,
          widthPt: inlineExtentPt,
          heightPt: header.advancePt,
        }),
        physicalBounds: Object.freeze({
          xPt: inlineStartPt,
          yPt: header.flowBounds.yPt,
          widthPt: inlineExtentPt,
          heightPt: header.advancePt,
        }),
      })] : []),
      ...(notes.length > 0 && notes.every((note) => note.flowDomainId === `notes:page:${page.pageIndex}`)
        ? [Object.freeze({
          id: `notes:page:${page.pageIndex}`,
          kind: 'footnote' as const,
          ...(noteRegion ? { sectionRegionId: noteRegion.id } : {}),
          logicalBounds: noteLogicalBounds,
          physicalBounds: notePhysicalBounds,
        })]
        // WORD_PER_COLUMN_FOOTNOTE_BANDS: one story domain per note band.
        : [...new Set(notes.map((note) => note.flowDomainId))].map((bandId) => {
          const members = notes.filter((note) => note.flowDomainId === bandId);
          const left = Math.min(...members.map((note) => note.flowBounds.xPt));
          const top = Math.min(...members.map((note) => note.flowBounds.yPt));
          const logicalBounds = Object.freeze({
            xPt: left,
            yPt: top,
            widthPt: Math.max(...members.map((note) => note.flowBounds.xPt + note.flowBounds.widthPt)) - left,
            heightPt: Math.max(...members.map((note) => note.flowBounds.yPt + note.flowBounds.heightPt)) - top,
          });
          return Object.freeze({
            id: bandId,
            kind: members[0]!.source.story === 'endnote' ? 'endnote' as const : 'footnote' as const,
            ...(noteRegion ? { sectionRegionId: noteRegion.id } : {}),
            logicalBounds,
            physicalBounds: noteRegion
              ? Object.freeze(transformRect(noteRegion.coordinateSpace.logicalToPhysical, logicalBounds))
              : logicalBounds,
          });
        })),
      ...pageObjectDomains,
      ...(footer ? [Object.freeze({
        id: `story:footer:page:${page.pageIndex}`,
        kind: 'footer' as const,
        logicalBounds: Object.freeze({
          xPt: inlineStartPt,
          yPt: footer.flowBounds.yPt,
          widthPt: inlineExtentPt,
          heightPt: footer.advancePt,
        }),
        physicalBounds: Object.freeze({
          xPt: inlineStartPt,
          yPt: footer.flowBounds.yPt,
          widthPt: inlineExtentPt,
          heightPt: footer.advancePt,
        }),
      })] : []),
    ];
    const existing = page.layers.roots.map((entry): PageLayerNode => entry);
    const firstNonLeading = existing.findIndex((entry) =>
      entry.layer !== 'background' && entry.layer !== 'behindText');
    const headerIndex = firstNonLeading < 0 ? existing.length : firstNonLeading;
    const withHeader = [
      ...existing.slice(0, headerIndex),
      ...(header?.blocks.map((node): PageLayerNode => ({
        layer: 'header', node, coordinateSpace,
      })) ?? []),
      ...existing.slice(headerIndex),
    ];
    let lastBodyIndex = -1;
    for (let index = 0; index < withHeader.length; index += 1) {
      if (withHeader[index]!.layer === 'body') lastBodyIndex = index;
    }
    const noteIndex = lastBodyIndex < 0 ? withHeader.length : lastBodyIndex + 1;
    const entries: PageLayerNode[] = [
      ...(background?.blocks.map((node): PageLayerNode => ({
        layer: 'background', node, coordinateSpace,
      })) ?? []),
      ...withHeader.slice(0, noteIndex),
      ...pageObjectNodes.map((node): PageLayerNode => ({
        layer: 'body', node, coordinateSpace: blankPageObjects ? coordinateSpace : 'section-logical',
      })),
      ...notes.map((node): PageLayerNode => ({
        layer: 'notes', node, coordinateSpace: 'section-logical',
      })),
      ...withHeader.slice(noteIndex),
      ...(footer?.blocks.map((node): PageLayerNode => ({
        layer: 'footer', node, coordinateSpace,
      })) ?? []),
    ];
    // The body pass collected only body diagnostics; these stories are
    // composed here, so their own diagnostics are collected here.
    storyDiagnostics.push(...[...(background?.blocks ?? []), ...(header?.blocks ?? []), ...pageObjectNodes, ...notes,
      ...(footer?.blocks ?? [])]
      .flatMap((node) => nestedStoryDiagnostics(node, visited)));
    return Object.freeze({
      ...page,
      // A parity blank page holding a page object is no longer blank: it
      // carries that drawing (LibreOffice draws it on the inserted page).
      ...(page.parityBlank && pageObjectSources.has(page.pageIndex) ? { parityBlank: false } : {}),
      flowDomains: Object.freeze([...page.flowDomains, ...storyDomains]),
      layers: createPageLayers(entries),
      readingOrder: Object.freeze([
        ...(background?.blocks.map((node) => node.id) ?? []),
        ...(header?.blocks.map((node) => node.id) ?? []),
        ...pageObjectNodes.map((node) => node.id),
        ...page.readingOrder,
        ...notes.map((note) => note.id),
        ...(footer?.blocks.map((node) => node.id) ?? []),
      ]),
    });
  });
  return Object.freeze({
    ...layout,
    pages: Object.freeze(pages),
    ...(storyDiagnostics.length > 0
      ? { diagnostics: Object.freeze([...layout.diagnostics, ...storyDiagnostics]) }
      : {}),
  });
}

function appendUnsupportedNotePositionDiagnostic(
  layout: DocumentLayout,
  kind: 'footnote' | 'endnote',
  position: string,
  fallback: 'pageBottom' | 'docEnd',
): DocumentLayout {
  return Object.freeze({
    ...layout,
    diagnostics: Object.freeze([...layout.diagnostics, Object.freeze({
      code: 'UNSUPPORTED_FEATURE' as const,
      severity: 'error' as const,
      message: `Unsupported ${kind} position ${JSON.stringify(position)}; `
        + `retained layout uses the ${fallback} fallback`,
    })]),
  });
}

/** The flow domain in which the section region holding `flowDomainId` opens
 * on `page`; its page-start prescan is where page-owned anchors register. */
function regionFlowDomainOpening(page: LayoutPage, flowDomainId: string): string {
  return page.sectionRegions.find((region) => region.flowDomainIds.includes(flowDomainId))
    ?.flowDomainIds[0] ?? flowDomainId;
}

/** Where the page opens, for a drawing of it anchored in `flowDomainId`. */
function pageOpeningRegistration(page: LayoutPage, flowDomainId: string) {
  const opening = page.sectionRegions[0];
  const own = page.sectionRegions.find((region) => region.flowDomainIds.includes(flowDomainId));
  const openingDomainId = opening?.flowDomainIds[0];
  if (!own || !openingDomainId || !placesDrawingsFromOpening(opening, own)) return undefined;
  const sectionMargins = sideMarginsUnlike(own, opening);
  return { flowDomainId: openingDomainId, ...(sectionMargins ? { sectionMargins } : {}) };
}

const placedTablesByInput = new WeakMap<BodyLayoutInput, ReadonlyMap<string, TableTextDistances>>();
/** The body tables whose place is the same in every column of a page, with
 * their distances from text. Each is settled on its own page
 * (word-page-table-page-registration), so no anchor plan holds them. Those of
 * vertical sections are unmeasured and stay in the plan. */
function pagePlacedTables(input: BodyLayoutInput): ReadonlyMap<string, TableTextDistances> {
  let tables = placedTablesByInput.get(input);
  if (!tables) {
    const found = new Map<string, TableTextDistances>();
    let section = input.initialSection;
    for (const entry of input.sequence) {
      if (entry.kind === 'begin-section') section = entry.section;
      else if (entry.kind === 'body-block' && entry.block.kind === 'table' && entry.block.pagePlacedFloatingTable
        && sectionWritingMode(section.context) === 'horizontal-tb') {
        found.set(sourceKey(entry.block.source), entry.block.pagePlacedFloatingTable);
      }
    }
    placedTablesByInput.set(input, tables = found);
  }
  return tables;
}

/** Flow order and anchor line of each page-owned drawing in a pass. */
function pageOwnedDrawingFlowPositions(layout: DocumentLayout) {
  const positions = new Map<string, Readonly<{ order: number; lineKey: string }>>();
  let order = 0;
  for (const page of layout.pages) {
    for (const node of page.layers.body) {
      if (node.kind !== 'paragraph' || node.drawings.length === 0) continue;
      pageOwnedAnchorKeysByLine(node).forEach((keys, lineIndex) => {
        for (const key of keys) {
          positions.set(key, Object.freeze({ order, lineKey: `${node.id}#${lineIndex}` }));
          order += 1;
        }
      });
    }
  }
  return positions;
}

/** `placedTables`: tables settled on their own page (pagePlacedTables);
 * `regionTables`: tables registered where their section region opens. */
function pageAnchorDestinationPlan(
  layout: DocumentLayout,
  placedTables: ReadonlyMap<string, TableTextDistances>,
  regionTables?: ReadonlySet<string>,
) {
  const destinations = new Map<string, PageWrapDestination>();
  for (const page of layout.pages) {
    for (const node of page.layers.body) {
      if (node.kind === 'table' && !node.ordinaryFlow
        && node.sectionFlowOwnership === 'page' && node.cellOwnerHost !== true) {
        if (placedTables.has(sourceKey(node.source))) continue;
        // §17.4.57 permits a page-positioned table to exclude text that
        // precedes it in source order. The first pass owns its actual page and
        // fragment extent; the next pass reserves exactly that page-local box.
        // Continuations switch to text-owned flow, so only the first root
        // fragment has page ownership and cursor (row 0, fragment 0).
        // Scope: this resolves an accepted page/margin root's collision with
        // preceding visible lines. It does not yet reinterpret §17.4.57's
        // logical anchor at the following regular paragraph when that owner
        // differs from the table's current source-page assignment.
        const occurrenceId = bodyRootFloatingTablePlacementKey(node.source, page.pageIndex, 0, 0);
        destinations.set(`table:${sourceKey(node.source)}`,
          Object.freeze({
            kind: 'floating-table',
            occurrenceId,
            tableSource: node.source,
            bounds: Object.freeze({ ...node.flowBounds }),
            pageIndex: page.pageIndex,
            // word-page-anchor-region-registration: only a table that would
            // otherwise alternate between columns (see the cycle recovery).
            flowDomainId: regionTables?.has(`table:${sourceKey(node.source)}`)
              ? regionFlowDomainOpening(page, node.flowDomainId) : node.flowDomainId,
          }));
        continue;
      }
      if (node.kind !== 'paragraph') continue;
      for (const drawing of node.drawings) {
        const anchor = drawing.anchorLayer;
        if (!anchor
          || anchor.horizontalOwnership !== 'page'
          || anchor.verticalOwnership !== 'page') continue;
        const occurrenceId = anchor.acquisitionOccurrenceId ?? anchor.occurrenceId;
        destinations.set(occurrenceId, Object.freeze({
          kind: 'drawing',
          occurrenceId,
          paragraphSource: node.source,
          pageIndex: page.pageIndex,
          // word-page-anchor-region-registration: register the drawing where
          // its page opens, so every column and section of it wraps, or else
          // where its section region opens.
          ...((anchor.placedFromPage && pageOpeningRegistration(page, node.flowDomainId))
            || { flowDomainId: regionFlowDomainOpening(page, node.flowDomainId) }),
        }));
      }
    }
  }
  return destinations;
}

/** The anchors a pass applying `plan` prescans when it opens this flow domain. */
function plannedPageStartAnchors(
  plan: ReadonlyMap<string, PageWrapDestination>,
  pageIndex: number,
  flowDomainId: string,
): PageStartAnchors {
  return Object.freeze([...plan.values()]
    .filter((destination): destination is Exclude<PageWrapDestination, { kind: 'frame-deferral' }> => (
      destination.kind !== 'frame-deferral'
      && destination.pageIndex === pageIndex && destination.flowDomainId === flowDomainId
    ))
    .map((destination) => destination.kind === 'drawing'
      ? Object.freeze({
          kind: 'drawing' as const,
          occurrenceId: destination.occurrenceId,
          paragraphSource: destination.paragraphSource,
          ...(destination.sectionMargins ? { sectionMargins: destination.sectionMargins } : {}),
        })
      : destination.kind === 'frame'
        ? Object.freeze({
            kind: 'frame' as const,
            occurrenceId: destination.occurrenceId,
            paragraphSource: destination.paragraphSource,
            carry: destination.carry,
          })
        : Object.freeze({
            kind: 'floating-table' as const,
            occurrenceId: destination.occurrenceId,
            tableSource: destination.tableSource,
            bounds: destination.bounds,
          })));
}

function pageStartAnchorsIdentity(anchors: PageStartAnchors): string {
  return anchors.map((anchor) => (anchor.kind === 'drawing'
    ? `drawing|${anchor.occurrenceId}|${sourceKey(anchor.paragraphSource)}`
    : anchor.kind === 'host-drawing'
      ? `host|${anchor.occurrenceId}|${sourceKey(anchor.paragraphSource)}|${JSON.stringify(anchor.carry)}`
      : anchor.kind === 'frame'
      ? `frame|${anchor.occurrenceId}|${sourceKey(anchor.paragraphSource)}|${JSON.stringify(anchor.carry)}`
      : `table|${anchor.occurrenceId}|${sourceKey(anchor.tableSource)}|${anchor.bounds.xPt}|${
        anchor.bounds.yPt}|${anchor.bounds.widthPt}|${anchor.bounds.heightPt}`)).join('\n');
}

/**
 * WORD_LATER_ANCHOR_EARLIER_LINE_WRAP / WORD_MODE14_TIGHT_ANCHOR_TOP_TOUCH:
 * the paragraph-relative wrapping drawings of a page that must also wrap
 * earlier lines of it. A drawing qualifies when it stands over the text of an
 * earlier column or section, or when its exclusion starts above its anchor
 * paragraph, or, for a compatibility-mode-14 wrapTight
 * drawing, when it starts exactly at the paragraph top and the paragraph's
 * first line could not be placed there. Each carries the geometry resolved in
 * this layout of the page (its first placement).
 */
function hostDrawingsOverEarlierLines(
  nodes: readonly ParagraphLayout[],
  /** All columns of `nodes` share one coordinate space. */
  crossesColumns: boolean,
): PlacedHostDrawing[] {
  const found: PlacedHostDrawing[] = [];
  if (!nodes.some((node) => node.drawings.length > 0)) return found;
  // Exclusions of drawings anchored in earlier paragraphs of this page, with
  // the top of their anchor paragraph.
  const earlier: Array<Readonly<{ paragraphTopPt: number; bounds: LayoutRect }>> = [];
  // Line bands of the paragraphs already laid out on this page: a carry
  // that meets none of them cannot change the page.
  const earlierBands: Array<Readonly<{ topPt: number; bottomPt: number; node: ParagraphLayout }>> = [];
  for (const node of nodes) {
    const bands = node.lines.length > 0
      ? node.lines.map((line) => Object.freeze({
        topPt: line.bounds.yPt,
        bottomPt: line.bounds.yPt + line.bounds.heightPt,
        node,
      }))
      : [Object.freeze({
        topPt: node.flowBounds.yPt,
        bottomPt: node.flowBounds.yPt + node.flowBounds.heightPt,
        node,
      })];
    if (node.drawings.length === 0) {
      earlierBands.push(...bands);
      continue;
    }
    const owned = new Set((node.anchorCollisions ?? []).map((entry) => entry.occurrenceId));
    const ownedExclusions = node.exclusions.filter((exclusion) => (
      exclusion.anchorOccurrenceId !== undefined && owned.has(exclusion.anchorOccurrenceId)
    ));
    const pending = () => ownedExclusions.forEach((exclusion) => earlier.push(Object.freeze({
      paragraphTopPt: node.flowBounds.yPt,
      bounds: exclusion.bounds,
    })));
    if (node.continuation?.continuesFromPrevious) {
      pending();
      earlierBands.push(...bands);
      continue;
    }
    const exclusions = new Map(node.exclusions.flatMap((exclusion) => (
      exclusion.anchorOccurrenceId ? [[exclusion.anchorOccurrenceId, exclusion] as const] : []
    )));
    // Retained ids are projected; acquisition and the page registry use the
    // acquisition occurrence id.
    const acquisitionIds = new Map(node.drawings.flatMap((drawing) => (
      drawing.anchorLayer
        ? [[drawing.anchorLayer.occurrenceId,
          drawing.anchorLayer.acquisitionOccurrenceId ?? drawing.anchorLayer.occurrenceId] as const]
        : []
    )));
    const frames = new Map((node.anchorFrames ?? []).flatMap((frame) => (
      frame.status === 'resolved' ? [[frame.occurrenceId, frame] as const] : []
    )));
    const paragraphTopPt = node.flowBounds.yPt;
    const firstLine = node.lines[0];
    const firstLinePushed = firstLine !== undefined
      && firstLine.bounds.yPt > paragraphTopPt + node.spacing.beforePt;
    for (const collision of node.anchorCollisions ?? []) {
      if (collision.verticalOwnership !== 'host') continue;
      const frame = frames.get(collision.occurrenceId);
      const exclusion = exclusions.get(collision.occurrenceId);
      if (!frame || !exclusion || frame.geometry.wrap.kind === 'none') continue;
      const topPt = exclusion.bounds.yPt;
      const contentTopPt = paragraphTopPt + node.spacing.beforePt;
      // The touch reaches back to the anchor paragraph of the earliest other
      // drawing that also meets the first-line band where the line started.
      const touchFromPt = exclusion.wordMode14TightAnchor === true
        && firstLinePushed
        && topPt === contentTopPt
        && firstLine !== undefined
        ? earlier.find((entry) => (
          entry.bounds.yPt < contentTopPt + firstLine.bounds.heightPt
            && entry.bounds.yPt + entry.bounds.heightPt > contentTopPt
        ))?.paragraphTopPt
        : undefined;
      const touch = touchFromPt !== undefined;
      const startsAbove = topPt < paragraphTopPt || touch;
      if (!startsAbove && !crossesColumns) continue;
      const carry: CarriedHostAnchor = Object.freeze({
        bounds: Object.freeze({ ...collision.bounds }),
        exclusionBounds: Object.freeze({ ...exclusion.bounds }),
        horizontalOwnership: collision.horizontalOwnership,
        verticalOwnership: collision.verticalOwnership,
        wrap: exclusion.wrap,
        wrapSide: frame.geometry.wrap.side,
        wrapDistances: Object.freeze({ ...frame.geometry.wrap.distances }),
        ...(frame.geometry.wrap.polygon
          ? { wrapPolygon: Object.freeze([...frame.geometry.wrap.polygon.points]) }
          : {}),
        ...(touch ? { topEdgeInclusiveFromYPt: touchFromPt } : {}),
        ...(exclusion.anchorLineExemptTopPt === undefined
          ? {} : { anchorLineExemptTopPt: exclusion.anchorLineExemptTopPt }),
      });
      // The line check's own predicate, so a carry is kept exactly when it
      // can change an earlier line. The text of another column or section of
      // the page counts where the drawing stands over it.
      const meets = createFloatLineBandPredicate(carriedFloatRect(carry));
      const { xPt, widthPt } = exclusion.bounds;
      let own = false;
      let other = false;
      for (const { topPt: bandTopPt, bottomPt, node: { flowDomainId, flowBounds, ordinaryFlow } } of earlierBands) {
        if (!meets(bandTopPt, bottomPt - bandTopPt)) continue;
        if (flowDomainId === node.flowDomainId) own ||= startsAbove;
        else if (ordinaryFlow && crossesColumns && flowBounds.xPt < xPt + widthPt
          && flowBounds.xPt + flowBounds.widthPt > xPt) other = true;
      }
      if (!own && !other) continue;
      const occurrenceId = acquisitionIds.get(collision.occurrenceId);
      if (occurrenceId === undefined) continue;
      found.push(Object.freeze({
        occurrenceId, paragraphSource: node.source, flowDomainId: node.flowDomainId,
        registeredIn: other ? nodes[0]!.flowDomainId : node.flowDomainId, carry,
      }));
    }
    pending();
    earlierBands.push(...bands);
  }
  return found;
}

/** The wrap geometry the page registry derives from a carried drawing (see
 * commitBodyFlowRegistryDelta and paragraphWrapExclusions). */
function carriedFloatRect(carry: CarriedHostAnchor): FloatRect {
  const bounds = carry.exclusionBounds;
  return {
    kind: 'shape',
    mode: carry.wrap === 'topAndBottom' ? 'topAndBottom' : 'square',
    authoredWrap: carry.wrap,
    ...(carry.wrapPolygon ? { wrapPolygon: carry.wrapPolygon } : {}),
    imageKey: 'carried-anchor',
    imageX: carry.bounds.xPt,
    imageY: carry.bounds.yPt,
    imageW: carry.bounds.widthPt,
    imageH: carry.bounds.heightPt,
    xLeft: bounds.xPt,
    xRight: bounds.xPt + bounds.widthPt,
    yTop: bounds.yPt,
    yBottom: bounds.yPt + bounds.heightPt,
    side: carry.wrapSide ?? 'bothSides',
    distLeft: 0, distRight: 0, distTop: 0, distBottom: 0,
    paraId: 0,
    ...(carry.topEdgeInclusiveFromYPt === undefined
      ? {} : { topEdgeInclusiveFromYPt: carry.topEdgeInclusiveFromYPt }),
    ...(carry.anchorLineExemptTopPt === undefined
      ? {} : { exemptLineTopPt: carry.anchorLineExemptTopPt }),
  };
}

/** Where the drawings of `nodes` stand, by acquisition occurrence. */
function placedHostDrawings(
  nodes: readonly ParagraphLayout[],
): Map<string, Readonly<{ flowDomainId: string; bounds: LayoutRect | undefined }>> {
  const placed = new Map<string, Readonly<{ flowDomainId: string; bounds: LayoutRect | undefined }>>();
  for (const node of nodes) {
    if (node.drawings.length === 0) continue;
    const collisions = new Map((node.anchorCollisions ?? []).map((entry) => [entry.occurrenceId, entry.bounds] as const));
    for (const { anchorLayer } of node.drawings) {
      if (!anchorLayer) continue;
      placed.set(anchorLayer.acquisitionOccurrenceId ?? anchorLayer.occurrenceId, Object.freeze({
        flowDomainId: node.flowDomainId, bounds: collisions.get(anchorLayer.occurrenceId),
      }));
    }
  }
  return placed;
}

function sameRect(left: LayoutRect | undefined, right: LayoutRect): boolean {
  return left !== undefined && left.xPt === right.xPt && left.yPt === right.yPt
    && left.widthPt === right.widthPt && left.heightPt === right.heightPt;
}

/**
 * The page-index bound below which a snapshot of an in-progress page-anchor
 * pass is final: no later pass of this convergence run can change those pages.
 *
 * A pass is a deterministic function of the body input, the reserves and the
 * balance plan — fixed for the whole run — and of the values carried between
 * passes: the anchor plan, the proven minimum table pages and the proven
 * anchor-line deferrals. The pass reads the carry only at the events it
 * reports through `onPageAnchorInput`; a deferral check that does not apply
 * changes nothing and is not a read. Two passes whose event reads agree up to
 * some moment are therefore in the same state at that moment, including every
 * page closed by then.
 *
 * Pass k+1 applies the plan pass k observed (`pageAnchorDestinationPlan`),
 * except that `resolveAnchorLineTests` may retest drawings on a page N, and
 * may prove new deferrals for page N, only where a drawing registered on N
 * did not land on N. Pass k's prescan of N then already disagrees with the
 * observed plan (the drawing is observed later, or not yet placed), so both
 * only affect pages at or after a disagreement. Each read can be predicted
 * from closed pages of pass k:
 *
 * - A prescan of page p reads the plan's destinations on (p, flow domain). Once
 *   p is closed, pass k's observed destinations there are final, and the read
 *   agrees iff they equal what pass k prescanned.
 * - A page-owned table floor read at page r changes the flow only when the
 *   floor exceeds r. The next floor is absent, carried, or proven from a table
 *   whose destination changed. The read agrees in every later pass iff the
 *   current floor does not exceed r, the table's destination is unchanged,
 *   and that destination lies on a page that itself stays final. A table
 *   reached before the bound but placed at or after it could still move, and
 *   its next floor could then act at r, so it lowers the bound to r.
 * - An applied anchor-line deferral at page r ends r above the anchor line;
 *   the bound stops at r. A carried proof for page p is verified only against
 *   this pass's own reads up to its anchor line on p, which agree in the next
 *   pass by induction; a new proof for the same anchor and page needs a
 *   disagreeing prescan of p.
 *
 * By induction every later pass, including the converged one, reproduces
 * pages below the returned bound exactly. The bound never exceeds the live
 * page, whose content is still open. The first pass, which prescans source
 * order rather than a plan, is covered by the same comparison.
 *
 * A second pass that runs while the first is still discovering
 * (`LeadingSecondPass`) applies a plan that so far holds only the pages the
 * first pass has closed. A table missing from that partial plan may still be
 * placed by the first pass, so its prior destination is unknown rather than
 * absent, and the bound stops at its reach page (`appliedPlanComplete`).
 *
 * Scope: this proves stability across anchor convergence only. Later
 * continuous-section balancing and header/footer reserve or pagination-field
 * convergence can still replace a provisional publication (`exact:false`).
 */
function anchorStablePageLimit(
  events: readonly PageAnchorInputEvent[],
  appliedPlan: ReadonlyMap<string, PageWrapDestination> | null,
  snapshot: BodyPaginationPassResult,
  placedTables: ReadonlyMap<string, TableTextDistances>,
  appliedPlanComplete = true,
): Readonly<{ limit: number; prescanDisagreementPage: number }> {
  const observed = pageAnchorDestinationPlan(snapshot.layout, placedTables);
  let limit = livePageIndex(snapshot);
  // A disagreeing prescan on a closed page stays disagreeing for the rest of
  // this pass, so its page also caps every later snapshot of the pass.
  let prescanDisagreementPage = Number.POSITIVE_INFINITY;
  const reachedTables: Array<Readonly<{ reachedPage: number; placedPage: number }>> = [];
  for (const event of events) {
    // Event pages never decrease: the flow only advances.
    if (event.pageIndex >= limit) break;
    if (event.kind === 'prescan') {
      const next = plannedPageStartAnchors(observed, event.pageIndex, event.flowDomainId);
      if (pageStartAnchorsIdentity(next) !== pageStartAnchorsIdentity(event.anchors)) {
        limit = event.pageIndex;
        prescanDisagreementPage = event.pageIndex;
        break;
      }
      continue;
    }
    if (event.kind === 'anchor-line-deferral') {
      // A deferral ends its page above the anchor line. The pages before it
      // are covered by the reads above; this page and later ones are not.
      limit = event.pageIndex;
      break;
    }
    const placed = observed.get(event.key);
    const prior = appliedPlan?.get(event.key);
    if ((appliedPlan !== null && prior === undefined && !appliedPlanComplete)
      || (event.floor !== undefined && event.floor > event.pageIndex)
      || placed?.kind !== 'floating-table'
      || (prior !== undefined && JSON.stringify(prior) !== JSON.stringify(placed))) {
      limit = event.pageIndex;
      break;
    }
    reachedTables.push(Object.freeze({
      reachedPage: event.pageIndex,
      placedPage: placed.pageIndex,
    }));
  }
  for (let lowered = true; lowered;) {
    lowered = false;
    for (const table of reachedTables) {
      if (table.reachedPage < limit && table.placedPage >= limit) {
        limit = table.reachedPage;
        lowered = true;
      }
    }
  }
  return Object.freeze({ limit, prescanDisagreementPage });
}

function anchorCarryIdentity(
  plan: ReadonlyMap<string, unknown>,
  deferrals: AnchorLineDeferrals,
): string {
  return `${anchorPlanIdentity(plan)}\u0004${anchorLineDeferralsIdentity(deferrals)}`;
}

/**
 * The next pass's drawing plan and anchor-line deferrals after a planned pass
 * (see anchor-line-deferral.ts for the Word rule).
 *
 * On each page N, the first anchor line in flow order whose page-owned
 * anchors were registered on N but landed after N is Word's next test on N.
 * When N registered exactly those anchors plus the anchors confirmed on N, the
 * pass is Word's counterfactual and proves the deferral. Otherwise the next
 * pass retests them on N with exactly that registration. A line reached later
 * on N than a failed test is never tested on N, because the failed test ends
 * the page above it.
 */
function resolveAnchorLineTests(
  pass: BodyPaginationPassResult,
  observed: Map<string, PageWrapDestination>,
  previous: AnchorLineDeferrals,
  prefixTests = false,
): Readonly<{ plan: ReadonlyMap<string, PageWrapDestination>; deferrals: AnchorLineDeferrals }> {
  const events = pass.anchorInputs;
  const prescansByPage = new Map<number, number[]>();
  events.forEach((event, index) => {
    if (event.kind !== 'prescan') return;
    const indexes = prescansByPage.get(event.pageIndex);
    if (indexes) indexes.push(index);
    else prescansByPage.set(event.pageIndex, [index]);
  });
  let positions: ReturnType<typeof pageOwnedDrawingFlowPositions> | null = null;
  let plan: Map<string, PageWrapDestination> | null = null;
  let deferrals: Map<string, AnchorLineDeferralProof> | null = null;
  for (const [pageIndex, indexes] of prescansByPage) {
    const registeredAt = new Map<string, number>();
    for (const index of indexes) {
      const event = events[index] as Extract<PageAnchorInputEvent, { kind: 'prescan' }>;
      for (const anchor of event.anchors) {
        if (anchor.kind === 'drawing' && !registeredAt.has(anchor.occurrenceId)) {
          registeredAt.set(anchor.occurrenceId, index);
        }
      }
    }
    const pushed = [...registeredAt.keys()].filter((key) => (
      (observed.get(key)?.pageIndex ?? -1) > pageIndex
    ));
    if (pushed.length === 0) continue;
    positions ??= pageOwnedDrawingFlowPositions(pass.layout);
    let first: string | null = null;
    for (const key of pushed) {
      const order = positions.get(key)?.order;
      if (order === undefined) continue;
      if (first === null || order < positions.get(first)!.order) first = key;
    }
    if (first === null) continue;
    const lineKey = positions.get(first)!.lineKey;
    const line = [...positions].filter(([, position]) => position.lineKey === lineKey)
      .map(([key]) => key);
    const registrationIndex = registeredAt.get(first)!;
    // Anchors on one line are tested together, in one registration.
    if (line.some((key) => registeredAt.get(key) !== registrationIndex)) continue;
    const tested = new Set(line);
    const exact = indexes.every((index) => {
      const event = events[index] as Extract<PageAnchorInputEvent, { kind: 'prescan' }>;
      return pageStartAnchorsIdentity(event.anchors.filter((anchor) => !tested.has(anchor.occurrenceId)))
        === pageStartAnchorsIdentity(plannedPageStartAnchors(observed, pageIndex, event.flowDomainId));
    });
    if (exact) {
      const proof = createAnchorLineDeferralProof(
        line,
        pageIndex,
        events,
        pass.serializedAnchorInputs,
        registrationIndex,
        pageStartAnchorsIdentity,
      );
      deferrals ??= new Map(previous);
      line.forEach((key) => deferrals!.set(anchorLineDeferralKey(key, pageIndex), proof));
      continue;
    }
    // Prefix tests (LIBRARY_ANCHOR_LINE_CYCLE_RECOVERY, cycle recovery only,
    // see `converge`): the retest below cannot record that the earlier lines
    // registered on N were accepted, so a pass that registers them again with
    // L, the last registered line, and pushes them all would retest the first
    // of them for ever. Instead L is deferred from N by this pass's proof and
    // the next pass registers the source-order prefix without L. The proof
    // applies only where a pass reaches L on N with exactly that prefix
    // registered, that is, where the prefix fits; when it does not, its own
    // last line is deferred the same way.
    if (prefixTests) {
      const lastKey = [...registeredAt.keys()].reduce<string | null>((latest, key) => {
        const order = positions!.get(key)?.order;
        return order !== undefined && (latest === null || order > positions!.get(latest)!.order) ? key : latest;
      }, null);
      const lastLineKey = lastKey === null ? null : positions.get(lastKey)!.lineKey;
      const lastLine = lastKey === null ? [] : [...positions]
        .filter(([, position]) => position.lineKey === lastLineKey)
        .map(([key]) => key);
      const lastRegistration = lastKey === null ? -1 : registeredAt.get(lastKey)!;
      if (lastKey !== null && lastLineKey !== lineKey
        && lastLine.every((key) => registeredAt.get(key) === lastRegistration
          && (observed.get(key)?.pageIndex ?? -1) > pageIndex)) {
        const proof = createAnchorLineDeferralProof(
          lastLine,
          pageIndex,
          events,
          pass.serializedAnchorInputs,
          lastRegistration,
          pageStartAnchorsIdentity,
        );
        deferrals ??= new Map(previous);
        lastLine.forEach((key) => deferrals!.set(anchorLineDeferralKey(key, pageIndex), proof));
        plan ??= new Map(observed);
        const deferred = new Set(lastLine);
        for (const key of registeredAt.keys()) {
          if (deferred.has(key) || !observed.has(key)) continue;
          const event = events[registeredAt.get(key)!] as Extract<PageAnchorInputEvent, { kind: 'prescan' }>;
          plan.set(key, Object.freeze({
            ...observed.get(key)!,
            pageIndex,
            flowDomainId: event.flowDomainId,
          }));
        }
        continue;
      }
    }
    plan ??= new Map(observed);
    const registration = events[registrationIndex] as Extract<PageAnchorInputEvent, { kind: 'prescan' }>;
    for (const key of line) {
      const destination = observed.get(key)!;
      plan.set(key, Object.freeze({
        ...destination,
        pageIndex,
        flowDomainId: registration.flowDomainId,
      }));
    }
  }
  return Object.freeze({ plan: plan ?? observed, deferrals: deferrals ?? previous });
}

function anchorPlanIdentity(plan: ReadonlyMap<string, unknown>): string {
  return JSON.stringify([...plan].sort(([left], [right]) => left.localeCompare(right)));
}

/** Source order of two page-owned table keys (`table:<story>:<instance>:<path>`):
 * body paths compare element by element, numerically. */
function compareTableSourceOrder(left: string, right: string): number {
  const path = (key: string) => key.slice(key.lastIndexOf(':') + 1).split('.').map(Number);
  const [a, b] = [path(left), path(right)];
  for (let index = 0; index < Math.min(a.length, b.length); index += 1) {
    if (a[index] !== b[index]) return a[index]! - b[index]!;
  }
  return a.length - b.length || (left < right ? -1 : left > right ? 1 : 0);
}

/** Source order of two page-owned drawings: their anchor paragraphs' body
 * paths element by element, then their occurrence keys (whose trailing
 * number follows the anchors' document order within one paragraph). */
function compareDrawingSourceOrder(
  leftKey: string,
  left: SourceRef,
  rightKey: string,
  right: SourceRef,
): number {
  for (let index = 0; index < Math.min(left.path.length, right.path.length); index += 1) {
    if (left.path[index] !== right.path[index]) return left.path[index]! - right.path[index]!;
  }
  if (left.path.length !== right.path.length) return left.path.length - right.path.length;
  const ordinal = (key: string) => Number(/(\d+)$/.exec(key)?.[1] ?? NaN);
  const byOrdinal = ordinal(leftKey) - ordinal(rightKey);
  return Number.isFinite(byOrdinal) && byOrdinal !== 0 ? byOrdinal
    : leftKey < rightKey ? -1 : leftKey > rightKey ? 1 : 0;
}

function changedAnchorKeys(
  applied: ReadonlyMap<string, PageWrapDestination>,
  observed: ReadonlyMap<string, PageWrapDestination>,
): ReadonlySet<string> {
  const changed = new Set<string>();
  for (const [key, destination] of applied) {
    if (JSON.stringify(destination) !== JSON.stringify(observed.get(key))) changed.add(key);
  }
  for (const key of observed.keys()) {
    if (!applied.has(key)) changed.add(key);
  }
  return changed;
}

/** The earliest page each changed anchor touches (applied or observed), as the
 * earliest such anchor and the earliest page of every other changed anchor. */
function earliestChangedPages(
  changed: ReadonlySet<string>,
  applied: ReadonlyMap<string, PageWrapDestination>,
  observed: ReadonlyMap<string, PageWrapDestination>,
): Readonly<{ first: Readonly<{ key: string; pageIndex: number }>; second: number }> {
  let first = { key: '', pageIndex: Infinity };
  let second = Infinity;
  for (const key of changed) {
    const pageIndex = Math.min(applied.get(key)?.pageIndex ?? Infinity, observed.get(key)?.pageIndex ?? Infinity);
    if (pageIndex < first.pageIndex) {
      second = first.pageIndex;
      first = { key, pageIndex };
    } else if (pageIndex < second) {
      second = pageIndex;
    }
  }
  return { first, second };
}

/** What a header/footer reserve repagination reads of the previous pass. */
type ReserveRepaginationCarry = Readonly<{
  fieldContexts: ReturnType<typeof paginationFieldPageContexts>;
  anchorPlan: ReturnType<typeof pageAnchorDestinationPlan>;
  /** The pass needed the page-scoped table floor proof (#2012). */
  pageScopedFloorProof: boolean;
  /** §17.11.19 eachPage: numbering inputs for the next pass. */
  footnoteNumbering?: FootnoteNumberingFeedback;
  /** PAGEREF texts of the next pass (reference-fields.ts). */
  references?: ReferenceResults;
  /** STYLEREF texts of the pages, for a page that the next pass opens anew. */
  pageStoryReferences?: readonly ReferenceResults[];
}>;

/** An unseeded run's second anchor pass, already advanced while the first
 * pass ran (see `paginateOpeningPassWithLeadingSecond`). */
type LeadingSecondPass = Readonly<{
  /** Whether the carry the solver hands its second step is exactly the one
   * this pass has been applying. */
  appliesCarry(
    plan: ReadonlyMap<string, PageWrapDestination>,
    minimumTablePageBySource: ReadonlyMap<string, number>,
    deferrals: AnchorLineDeferrals,
  ): boolean;
  /** Completes the pass from where it stands. */
  finish(): PaginationSteps<BodyPaginationPassResult>;
}>;

const ANCHOR_PASS_BASE_LIMIT = 16;

/** Passes whose anchor run needed the page-scoped table floor proof (#2012).
 * Balance and header/footer reserve reruns of the same document start in that
 * mode instead of failing their strict runs again. */
const pageScopedFloorProofPasses = new WeakSet<BodyPaginationPassResult>();

/** Page numbering is not an input of `pageAnchorDestinationPlan`; a closed page
 * is finalized with this placeholder only to read its destinations. */
const CLOSED_PAGE_NUMBER = Object.freeze({
  displayNumber: 0,
  format: 'decimal',
  sectionOccurrenceId: '',
});

/** A run whose page anchors settle only without the drawings over earlier
 * lines is repeated without those, so they never make a document fail. */
function* paginateBodyWithAnchorConvergenceSteps(
  ...run: Parameters<typeof convergeBodyAnchorsSteps> extends [unknown, ...infer Rest] ? Rest : never
): PaginationSteps<BodyPaginationPassResult> {
  const hostDrawingRun: HostDrawingRun = { settles: true, found: false };
  try {
    return yield* convergeBodyAnchorsSteps(hostDrawingRun, ...run);
  } catch (error) {
    if (!hostDrawingRun.found || !(error instanceof LayoutInvariantError) || error.code !== 'NON_CONVERGENCE') throw error;
    return yield* convergeBodyAnchorsSteps({ settles: false, found: false }, ...run);
  }
}

function* convergeBodyAnchorsSteps(
  hostDrawingRun: HostDrawingRun,
  input: BodyLayoutInput,
  services: LayoutServices,
  options: LayoutOptions,
  reserves: readonly HeaderFooterReserve[],
  balancePlan: BodyBalancePlan,
  publisher?: BodyPagePublisher,
  seedPlan?: ReturnType<typeof pageAnchorDestinationPlan>,
  pageScoped = false,
): PaginationSteps<BodyPaginationPassResult> {
  let pageOwnedAnchorCount = 0;
  const placedTables = pagePlacedTables(input);
  for (const entry of input.sequence) {
    if (entry.kind !== 'body-block' || (entry.block.kind === 'table' && placedTables.has(sourceKey(entry.block.source)))) continue;
    pageOwnedAnchorCount += entry.block.kind === 'paragraph'
      ? entry.block.pageOwnedAnchorOccurrenceIds?.length ?? 0
      : entry.block.pageOwnedFloatingTable === true ? 1 : 0;
  }
  // Operational resource guard, not a claim about the state space. Pages
  // before the first disagreeing read are final (`anchorStablePageLimit`), and
  // once they are, one anchor line's Word test needs at most four passes:
  // observe the line, retest it with exactly the anchors confirmed before it,
  // prove the deferral, apply it. Anchor tests on later pages wait for the
  // pages before them, so the budget grows with the anchors, not a constant.
  const internalLimitScale = layoutLimitScaleOf(services);
  const anchorPassAllowance = (anchorCount: number) => scaleInternalLimit(
    ANCHOR_PASS_BASE_LIMIT + 4 * anchorCount, internalLimitScale,
  );
  let anchorPassLimit = anchorPassAllowance(pageOwnedAnchorCount);
  // A carry-free pass may change from the first page that holds a frame which
  // WORD_TEXT_FRAME_PRECEDING_TEXT_PUSH carries.
  const carryBounded = (limit: (pass: BodyPaginationPassResult) => number) =>
    (pass: BodyPaginationPassResult) => Math.min(
      limit(pass),
      firstFrameCarryPage(pass),
    );
  // Every anchor pass may publish, but only the leading pages
  // `anchorStablePageLimit` proves every later pass of this run reproduces. A
  // seeded run never publishes: it can be abandoned for an unseeded retry,
  // whose passes form a different chain.
  const anchorPassObserver = (
    appliedPlan: ReadonlyMap<string, PageWrapDestination> | null,
    appliedPlanComplete: () => boolean = () => true,
  ): BodyPaginationPassObserver | undefined => {
    if (!publisher || seedPlan) return undefined;
    const events: PageAnchorInputEvent[] = [];
    // A prescan disagreement on a closed page is permanent for this pass.
    let ceiling = Number.POSITIVE_INFINITY;
    return passPublicationObserver(publisher, carryBounded((pass) => {
      const stable = anchorStablePageLimit(events, appliedPlan, pass, placedTables, appliedPlanComplete());
      ceiling = Math.min(ceiling, stable.prescanDisagreementPage);
      return stable.limit;
    }), {
      onPageAnchorInput: (event) => { events.push(event); },
      onPageAnchorRollback: (pageIndex) => {
        while (events.length > 0 && events[events.length - 1]!.pageIndex >= pageIndex) events.pop();
        // Recompute the ceiling from retained closed-page reads at the next
        // publication. A rejected live-page read is not a permanent mismatch.
        ceiling = Number.POSITIVE_INFINITY;
      },
      canExtend: () => ceiling > publisher.publishedPages,
    });
  };
  /**
   * The unseeded run's first pass, with its second pass advanced behind it.
   *
   * The second pass applies the plan the first one observes. It reads that
   * plan only where it opens a page or flow domain (`pageStartAnchors`), and
   * only that page's destinations. A page the first pass has closed keeps its
   * destinations: tables are placed at or after the page that reaches them and
   * drawings on their anchor paragraph's page, so neither lands on a closed
   * page. The second pass may therefore lay out every page whose opening reads
   * fall on pages the first pass has closed, with the result identical to the
   * same pass started after the first one finishes. Its proven-stable prefix
   * (`anchorStablePageLimit`) can then be published while the first pass is
   * still discovering destinations, instead of only after it, which for a
   * document that opens with a page-positioned table is the whole first pass.
   *
   * The plan view grows in page order, as `pageAnchorDestinationPlan` builds
   * the full plan, from each page draft the first pass closes (no snapshot of
   * the pass is composed, so discovery stays linear in the page count). A
   * second-pass read of a page not yet closed suspends that pass; the driver
   * then steps the first pass, every step a scheduler suspension point, until
   * the page closes. When the first pass finishes, the next solver step must
   * apply exactly the view's plan, entry for entry; otherwise the overlapped
   * pass is discarded and the ordinary second pass runs instead. Final
   * output never depends on whether the overlap was used, only publication
   * timing does.
   */
  function* paginateOpeningPassWithLeadingSecond(): Generator<number, Readonly<{
    first: BodyPaginationPassResult;
    second: LeadingSecondPass | null;
  }>, void> {
    const view = new Map<string, PageWrapDestination>();
    // Pages below this index are closed in the first pass.
    let closedBefore = 0;
    let abandoned = false;
    // A note permission granted while the passes overlap reaches pages the
    // second pass may already have laid out without it, unlike the ordinary
    // second pass, which starts with it (#2113). Stop overlapping then.
    const overlapPolicy = noteOverflowPolicyOf(services);
    const overlapPermissions = overlapPolicy?.permissionCount ?? 0;
    const permissionsChanged = () => (overlapPolicy?.permissionCount ?? 0) !== overlapPermissions;
    const addDestinations = (pages: readonly LayoutPage[]) => {
      for (const [key, destination] of pageAnchorDestinationPlan({ pages, diagnostics: [] }, placedTables)) {
        // A destination on a closed page cannot reappear on a later one; if
        // it ever did, the view would not be the plan, so stop overlapping.
        if (view.has(key)) {
          abandoned = true;
          return;
        }
        view.set(key, destination);
      }
    };
    let firstResult: BodyPaginationPassResult | null = null;
    let secondResult: BodyPaginationPassResult | null = null;
    let secondLive = -1;
    // The page whose plan the suspended second pass is waiting for.
    let secondWaitsFor: number | null = null;
    const firstPublisher = anchorPassObserver(null)!;
    const firstObserver: BodyPaginationPassObserver = {
      shouldPublish: (committedPages) => firstPublisher.shouldPublish(committedPages),
      publish: (pass, processedEntries, noteLimit) => firstPublisher.publish(pass, processedEntries, noteLimit),
      onPageAnchorInput: (event) => firstPublisher.onPageAnchorInput?.(event),
      onPageAnchorRollback: (pageIndex) => firstPublisher.onPageAnchorRollback?.(pageIndex),
      // Destinations come from each newly closed page alone: they depend
      // only on that page's body nodes and section regions, not on page
      // numbering or later pages, so no snapshot of the pass is composed.
      onPageDrafts: (pages) => {
        if (abandoned) return;
        const closed = pages.length - 1;
        if (closed <= closedBefore) return;
        const finalized: LayoutPage[] = [];
        for (let index = closedBefore; index < closed; index += 1) {
          const draft = pages[index]!;
          if (draft.kind !== 'content') continue;
          // Section-owned identity is fixed once the previous page is (a
          // parity blank counts, §17.6.10); resolve it as `finalize` does so
          // a bordered page is built from the same facts.
          const firstSectionOwnedPage = index === 0
            || pages[index - 1]!.accumulator.sectionOccurrenceId !== draft.accumulator.sectionOccurrenceId;
          finalized.push(finalizeLayoutPage(draft.accumulator, CLOSED_PAGE_NUMBER, firstSectionOwnedPage));
        }
        addDestinations(finalized);
        closedBefore = closed;
      },
    };
    const first = paginateBodyPassSteps(
      hostDrawingRun, input, services, options, reserves, null, null, balancePlan, firstObserver, null,
    );
    const secondPublisher = anchorPassObserver(view, () => firstResult !== null)!;
    const secondObserver: BodyPaginationPassObserver = {
      shouldPublish: (committedPages) => !abandoned && secondPublisher.shouldPublish(committedPages),
      publish: (pass, processedEntries, noteLimit) => secondPublisher.publish(pass, processedEntries, noteLimit),
      // One body entry can open several pages. The second pass suspends
      // until the first has closed the page this read needs.
      pageAnchorPlanPending: (pageIndex) => {
        secondWaitsFor = !abandoned && firstResult === null && closedBefore <= pageIndex
          ? pageIndex
          : null;
        return secondWaitsFor !== null;
      },
      onPageAnchorInput: (event) => secondPublisher.onPageAnchorInput?.(event),
      onPageAnchorRollback: (pageIndex) => secondPublisher.onPageAnchorRollback?.(pageIndex),
    };
    const second = paginateBodyPassSteps(
      hostDrawingRun, input, services, options, reserves, view, new Map(), balancePlan, secondObserver, null,
    );
    // Both passes advance one suspension at a time, each forwarded to the
    // scheduler, so host turns and cancellation are never starved.
    const secondMayStep = () => {
      if (!abandoned && permissionsChanged()) abandoned = true;
      return !abandoned && secondResult === null && (
        secondWaitsFor !== null
          ? closedBefore > secondWaitsFor
          // Keep the second pass at most one page behind the closed prefix.
          : closedBefore > secondLive + 1);
    };
    while (firstResult === null) {
      if (secondMayStep()) {
        const next = second.next();
        if (next.done) secondResult = next.value;
        else {
          if (secondWaitsFor === null) secondLive = next.value - 1;
          yield next.value;
        }
        continue;
      }
      const step = first.next();
      if (step.done) {
        firstResult = step.value;
        if (!abandoned) {
          addDestinations(step.value.layout.pages.filter((page) => page.pageIndex >= closedBefore));
        }
        break;
      }
      yield step.value;
    }
    const firstPass = firstResult as BodyPaginationPassResult | null;
    if (firstPass === null) throw new Error('The opening anchor pass did not complete');
    if (permissionsChanged()) abandoned = true;
    if (abandoned) return Object.freeze({ first: firstPass, second: null });
    const appliedPlan = JSON.stringify([...view]);
    return Object.freeze({
      first: firstPass,
      second: Object.freeze({
        appliesCarry: (
          plan: ReadonlyMap<string, PageWrapDestination>,
          minimumTablePageBySource: ReadonlyMap<string, number>,
          deferrals: AnchorLineDeferrals,
        ) => (
          minimumTablePageBySource.size === 0 && deferrals.size === 0
          && JSON.stringify([...plan]) === appliedPlan
        ),
        finish: function* () {
          if (abandoned) throw new Error('An abandoned overlapped anchor pass cannot finish');
          return secondResult ?? (yield* second);
        },
      }),
    });
  }
  // Tables that this run registers where their section region opens.
  const regionTables = new Set<string>();
  // The plan the most recent converge step observed; at a fixed point it is
  // the plan its returned pass applied.
  let convergedPlan: ReadonlyMap<string, PageWrapDestination> = new Map();
  let convergedFloors: ReadonlyMap<string, number> = new Map();
  const converge = function* (
    // `null` throughout, matching the solver's first-pass `previous`: an
    // unseeded run has no applied plan, which is not an omitted argument.
    initialPlan: ReadonlyMap<string, PageWrapDestination> | null,
    publish: boolean,
    laterPagesIsolated = false,
    // Floors an earlier page-scoped run proved; retained like recovery floors.
    initialFloors: ReadonlyMap<string, number> | null = null,
  ) {
    type AnchorPassCarry = Readonly<{
      plan: ReadonlyMap<string, PageWrapDestination>;
      minimumTablePageBySource: ReadonlyMap<string, number>;
      deferrals: AnchorLineDeferrals;
    }>;
    const noDeferrals: AnchorLineDeferrals = new Map();
    const settledFloors = new Map<string, number>(initialFloors ?? []);
    // Set by cycle recovery: anchor lines are tested by source-order prefix
    // (see `resolveAnchorLineTests`). A fixed input of every later pass.
    let prefixTests = false;
    let lineRecoveryBudgeted = false;
    // Anchor-line floors settled by cycle recovery, by drawing key.
    const settledLineFloors = new Map<string, number>();
    let restart: AnchorPassCarry | null = null;
    const latest: { carry: AnchorPassCarry | null } = { carry: null };
    let remainingPasses = anchorPassLimit;
    // Only the unseeded publishing run publishes, so only it overlaps its
    // second pass with its first (see `LeadingSecondPass`).
    let leadingSecond: LeadingSecondPass | null = null;
    const identity = (value: AnchorPassCarry) => anchorCarryIdentity(value.plan, value.deferrals)
      // Preserve main's detector until recovery. Once floors are pinned, they
      // are persistent solver input and must participate in exact equality.
      + (settledFloors.size > 0 ? `\u0005${anchorPlanIdentity(value.minimumTablePageBySource)}` : '');
    for (;;) {
      try {
        return (yield* convergeExactStateSteps<AnchorPassCarry & Readonly<{
          pass: BodyPaginationPassResult;
        }>, number, AnchorPassCarry>({
          ...(restart
            ? { seedState: identity(restart) }
            : initialPlan !== null ? { seedState: anchorCarryIdentity(initialPlan, noDeferrals) } : {}),
          step: function* anchorPass(carried) {
            const previous = carried ?? restart;
            const appliedPlan = previous !== null ? previous.plan : initialPlan;
            const appliedDeferrals = previous?.deferrals ?? noDeferrals;
            const overlapsSecond = publish && publisher !== undefined && seedPlan === undefined
              && previous === null && appliedPlan === null;
            const leading = leadingSecond;
            leadingSecond = null;
            const pass = overlapsSecond
              ? yield* (function* () {
                const opening = yield* paginateOpeningPassWithLeadingSecond();
                leadingSecond = opening.second;
                return opening.first;
              })()
              : leading !== null && previous !== null
                && leading.appliesCarry(previous.plan, previous.minimumTablePageBySource, appliedDeferrals)
                ? yield* leading.finish()
                : yield* paginateBodyPassSteps(
                  hostDrawingRun,
                  input,
                  services,
                  options,
                  reserves,
                  appliedPlan,
                  previous?.minimumTablePageBySource ?? (settledFloors.size > 0 ? settledFloors : null),
                  balancePlan,
                  publish ? anchorPassObserver(appliedPlan) : undefined,
                  appliedDeferrals.size > 0 ? appliedDeferrals : null,
                );
            const observed = pageAnchorDestinationPlan(pass.layout, placedTables, regionTables);
            for (const [key, destination] of keptFrameCarries(appliedPlan, pass)) {
              observed.set(key, destination);
            }
            // The unseeded pass registers source-order estimates, not anchor
            // lines that reached their page, so it proves nothing about them.
            const lineTests: ReturnType<typeof resolveAnchorLineTests> = appliedPlan === null
              ? Object.freeze({ plan: observed, deferrals: appliedDeferrals })
              : resolveAnchorLineTests(pass, observed, appliedDeferrals, prefixTests);
            const minimumTablePageBySource = new Map<string, number>();
            // Compare all destinations once. Testing every table against a fresh
            // copy of the full plan would make table-heavy documents quadratic.
            // A table floor needs the next pass to differ from this one only in
            // that table's registration, so no drawing retest or new deferral.
            const changedKeys = previous && appliedPlan
              && lineTests.plan === observed && lineTests.deferrals === appliedDeferrals
              ? changedAnchorKeys(appliedPlan, observed)
              : null;
            // With `laterPagesIsolated`, anchors registered and observed only on
            // pages after the table's registered page are ignored: pages are laid
            // out in order, so they cannot change whether its preceding text
            // fitted there. The two earliest changed pages answer that for every
            // table in one scan.
            const earliestChanges = laterPagesIsolated && changedKeys
              ? earliestChangedPages(changedKeys, appliedPlan!, observed)
              : null;
            for (const [key, destination] of observed) {
              if (destination.kind !== 'floating-table') continue;
              const prior = appliedPlan?.get(key);
              if (prior?.kind !== 'floating-table' || !changedKeys) continue;
              if (earliestChanges) {
                const otherPage = earliestChanges.first.key === key
                  ? earliestChanges.second
                  : earliestChanges.first.pageIndex;
                if (otherPage <= prior.pageIndex) continue;
              } else if (changedKeys.size > 1 || (changedKeys.size === 1 && !changedKeys.has(key))) {
                continue;
              }
              // Only this table's changed exclusion can have moved its source in
              // this run: input, reserves, and every other page anchor are fixed.
              // Recheck the next candidate page, not the observed source page.
              const provenPage = destination.pageIndex > prior.pageIndex
                ? prior.pageIndex + 1
                : previous?.minimumTablePageBySource.get(key);
              if (provenPage !== undefined) minimumTablePageBySource.set(key, provenPage);
            }
            // Only cycle recovery retains floors across passes. Ordinary runs
            // keep the original single-table proof and its exact output unchanged.
            for (const [key, pageIndex] of settledFloors) {
              const floor = Math.max(pageIndex, minimumTablePageBySource.get(key) ?? pageIndex);
              settledFloors.set(key, floor);
              minimumTablePageBySource.set(key, floor);
            }
            convergedPlan = lineTests.plan;
            convergedFloors = minimumTablePageBySource;
            latest.carry = Object.freeze({
              plan: lineTests.plan,
              minimumTablePageBySource,
              deferrals: lineTests.deferrals,
            });
            return Object.freeze({
              pass,
              plan: lineTests.plan,
              minimumTablePageBySource,
              deferrals: lineTests.deferrals,
            });
          },
          stateOf: identity,
          // The next anchor pass reads only the plan, the proven table pages and
          // the proven anchor-line deferrals; the superseded pass (its whole
          // layout) is not carried into it.
          carry: (value) => Object.freeze({
            plan: value.plan,
            minimumTablePageBySource: value.minimumTablePageBySource,
            deferrals: value.deferrals,
          }),
          limit: remainingPasses,
        })).value.pass;
      } catch (error) {
        // Keep the existing unseeded retry for a carried plan. Only an
        // otherwise-fatal source-order cycle enters recovery, so successful
        // retry paths retain their output.
        leadingSecond = null;
        if ((initialPlan !== null && publish) || !(error instanceof ExactConvergenceError)
          || latest.carry === null) throw error;
        // §17.4.57 defines page-relative geometry but not this solver's cycle
        // recovery. `word-page-table-later-yields`: pin only the last
        // oscillating table (in source order) to the latest page it reached
        // in the repeated cycle, and let the earlier tables settle around it;
        // a persisting cycle pins the next one on the following recovery.
        // Never return a pass with stale exclusions: normal acquisition then
        // rebuilds text and table placement with these floors.
        const repeated = error.states.at(-1)!;
        const cycle = (error.reason === 'limit' ? error.states : error.states.slice(error.states.indexOf(repeated), -1))
          .map((state) => new Map(JSON.parse(state.split('\u0004')[0]!) as Array<[string, PageWrapDestination]>));
        // A table that covers the column its text stood in moves the text to
        // the next column. Registered there it frees the first column again,
        // and the passes alternate between columns of one page. Such a table
        // is registered where its region opens instead.
        if (error.reason === 'cycle') {
          const columns = new Map<string, Set<string>>();
          for (const plan of cycle) for (const [key, destination] of plan) {
            if (destination.kind !== 'floating-table' || regionTables.has(key)) continue;
            const at = `${key}|${destination.pageIndex}`;
            columns.set(at, (columns.get(at) ?? new Set()).add(destination.flowDomainId));
          }
          const alternating = [...columns].filter(([, domains]) => domains.size > 1);
          if (alternating.length > 0) {
            for (const [at] of alternating) regionTables.add(at.slice(0, at.lastIndexOf('|')));
            remainingPasses -= error.passes;
            if (remainingPasses < 2) throw new ExactConvergenceError('limit', error.states, anchorPassLimit);
            restart = latest.carry;
            continue;
          }
        }
        if (!publish) throw error;
        const changed = new Set<string>();
        const later = new Map<string, number>();
        const earliest = new Map<string, number>();
        const laterDrawings = new Map<string, Readonly<{ pageIndex: number; source: SourceRef }>>();
        for (const plan of cycle) {
          for (const key of changedAnchorKeys(cycle[0]!, plan)) changed.add(key);
          for (const [key, destination] of plan) {
            if (destination.kind === 'drawing') {
              const prior = laterDrawings.get(key);
              if (!prior || destination.pageIndex > prior.pageIndex) {
                laterDrawings.set(key, { pageIndex: destination.pageIndex, source: destination.paragraphSource });
              }
            }
            if (destination.kind !== 'floating-table') continue;
            later.set(key, Math.max(later.get(key) ?? -1, destination.pageIndex));
            earliest.set(key, Math.min(earliest.get(key) ?? Infinity, destination.pageIndex));
          }
        }
        // The run at its pass limit (see the last step below): only tables
        // change, each on the one page where it stands.
        const drifting = [...changed].every((key) => later.has(key) && later.get(key) === earliest.get(key));
        if (error.reason === 'limit' && (changed.size === 0 || !drifting)) throw error;
        // A table that stayed on one page through the whole cycle is not
        // pinned to it: the floor holds in every pass already, so the same
        // cycle would run again and use up the passes of the steps below.
        const pinned = [...later]
          .filter(([key, pageIndex]) => changed.has(key) && pageIndex > (settledFloors.get(key) ?? earliest.get(key)!))
          .sort(([left], [right]) => compareTableSourceOrder(right, left))[0];
        // LIBRARY_ANCHOR_LINE_CYCLE_RECOVERY (library policy, not a Word
        // measurement). `word-page-anchor-line-deferral` tests anchor lines
        // in flow order, each with the anchors accepted before it, but the
        // plan does not record acceptance: a test that also pushes earlier
        // accepted lines, or a deferral that moves a keepNext, keepLines or
        // widow-control group, can make the run alternate. Without a table to
        // pin, recover in two stages, each entered once per run:
        // 1. Prefix tests (`resolveAnchorLineTests`): later lines are deferred
        //    first by context-checked proofs, on every page in one pass.
        // 2. If that still cycles, floor the last oscillating drawing in
        //    source order at the latest page it reached in the cycle, so its
        //    line starts no earlier page; a persisting cycle floors the next.
        //    A floor holds in every page context, so a kept group moves with
        //    it as one unit.
        // This recovers convergence where the contextual tests cycle, within
        // the bounded pass budget below (beyond it the run still fails
        // closed); it claims no fidelity. Only otherwise-fatal cycles get
        // here, so converging runs keep their output.
        const drawingCycle = [...changed].some((key) => laterDrawings.has(key));
        const floored = pinned || !prefixTests ? undefined : [...laterDrawings]
          .filter(([key, { pageIndex }]) => changed.has(key) && pageIndex > (settledLineFloors.get(key) ?? -1))
          .sort(([leftKey, left], [rightKey, right]) => compareDrawingSourceOrder(
            rightKey, right.source, leftKey, left.source,
          ))[0];
        if (pinned) settledFloors.set(pinned[0], pinned[1]);
        else if (!prefixTests && drawingCycle) prefixTests = true;
        else if (floored) settledLineFloors.set(floored[0], floored[1].pageIndex);
        else {
          // A table can also alternate on the one page where it stands: the
          // footnotes of the text before it decide how much of the table the
          // page holds, and that part decides which of the text and its
          // footnotes stay on the page. No page is left to pin, so the last
          // such table starts the next page, clear of that text (library
          // policy, not a Word measurement: the document has to open).
          const moved = [...later].filter(([key]) => changed.has(key))
            .sort(([left], [right]) => compareTableSourceOrder(right, left))[0];
          // The table may also gain one line in each pass until the passes
          // run out: every line narrows the text beside it by one more, and
          // that text then leaves the table the room of one more line.
          // Otherwise only in the page-scoped run, the last one before the
          // document fails; it proves no floor of a table that keeps its
          // page, so it would repeat the passes of a drifting run.
          if (!moved || !(laterPagesIsolated || drifting)) throw error;
          settledFloors.set(moved[0], Math.max(moved[1], settledFloors.get(moved[0]) ?? 0) + 1);
        }
        // Every settlement strictly raises a table floor or an anchor-line
        // floor, or enters prefix tests once. All restarts share the run's
        // operational pass budget, so the total work stays bounded however
        // many settlements a document needs. Recovery that pins no
        // table to a page it reached adds that budget once more for the
        // whole run (each of its settlements needs a cycle of a few
        // passes), never per settlement.
        remainingPasses -= error.passes;
        if (!pinned && !lineRecoveryBudgeted) {
          lineRecoveryBudgeted = true;
          remainingPasses += anchorPassLimit;
        }
        if (remainingPasses < 2) {
          throw new ExactConvergenceError('limit', error.states, anchorPassLimit);
        }
        const floors = new Map(latest.carry.minimumTablePageBySource);
        for (const [key, pageIndex] of settledFloors) {
          floors.set(key, Math.max(pageIndex, floors.get(key) ?? pageIndex));
        }
        const deferrals = new Map(latest.carry.deferrals);
        for (const [key, pageIndex] of settledLineFloors) {
          deferrals.set(anchorLineFloorKey(key), anchorLineFloor(key, pageIndex));
        }
        restart = Object.freeze({ ...latest.carry, minimumTablePageBySource: floors, deferrals });
      }
    }
  };
  // Whether this document needs the page-scoped floor proof (#2012): set when
  // the carry-free run needed it, or by an earlier run of the same document
  // (balance and header/footer reserve reruns). The frame carry runs
  // settle the same tables, so they use it too, seeded with its floors.
  let pageScopedFloorProof = pageScoped;
  const carryFree = function* () {
    if (pageOwnedAnchorCount === 0) {
      return yield* paginateBodyPassSteps(
        hostDrawingRun, input, services, options, reserves, null, null, balancePlan,
        publisher ? passPublicationObserver(publisher, carryBounded(livePageIndex)) : undefined,
      );
    }
    const seededThenUnseeded = function* (scoped: boolean) {
      try {
        return yield* converge(seedPlan ?? null, true, scoped);
      } catch (error) {
        if (!seedPlan || !(error instanceof ExactConvergenceError)) throw error;
        // A plan carried from another reserve/balance run is only a starting
        // estimate. Its former page ownership may be invalid in this run; retry
        // once from the unseeded source order before reporting non-convergence.
        return yield* converge(null, true, scoped);
      }
    };
    try {
      if (pageScopedFloorProof) return yield* seededThenUnseeded(true);
      try {
        return yield* seededThenUnseeded(false);
      } catch (error) {
        if (!(error instanceof ExactConvergenceError)) throw error;
        // #2012: when a table move shifts the tables of later sections, every
        // pass changes several anchors and the single-table floor proof never
        // holds, so the run alternates until its limit. Retry with the proof
        // scoped to pages up to the table's own. Only runs that would otherwise
        // fail take this path, so every converging layout is unchanged.
        pageScopedFloorProof = true;
        return yield* converge(null, true, true);
      }
    } catch (error) {
      if (error instanceof ExactConvergenceError) {
        throw new LayoutInvariantError(
          'NON_CONVERGENCE',
          error.reason === 'cycle'
            ? 'Page-anchor destination acquisition repeated an exact-state cycle'
            : `Page-anchor destination acquisition reached the operational pass limit ${anchorPassLimit}`,
        );
      }
      throw error;
    }
  };
  const settled = yield* carryFree();
  if (pageScopedFloorProof) pageScopedFloorProofPasses.add(settled);
  let carried = settled;
  // WORD_TEXT_FRAME_PRECEDING_TEXT_PUSH: frames are carried one pusher per
  // frame run and pass, in source order, because each push moves the text the
  // later frames of that run are placed from. A frame that once lost its carry
  // is never carried again, so every round adds a frame group and the rounds
  // are bounded by the frame groups of the document.
  const everCarried = new Set<string>();
  let applied = convergedPlan;
  // Every round adds a plan entry (a carry or a frame-run deferral) that is
  // never re-added; the cap is an operational guard against an unbounded run
  // of deferrals, reported like the anchor solver's own pass limit.
  const roundLimit = anchorPassAllowance(carried.frameObservations.length);
  for (let round = 0; ; round += 1) {
    const next = frameCarryPlan(carried, applied, everCarried);
    if (next === null) {
      if (pageScopedFloorProof) pageScopedFloorProofPasses.add(carried);
      return carried;
    }
    if (round >= roundLimit) {
      throw new LayoutInvariantError(
        'NON_CONVERGENCE',
        `Text-frame carry reached the operational round limit ${roundLimit}`,
      );
    }
    const frameEntries = [...next.values()]
      .filter((destination) => destination.kind === 'frame' || destination.kind === 'frame-deferral').length;
    anchorPassLimit = anchorPassAllowance(pageOwnedAnchorCount + frameEntries);
    try {
      carried = yield* converge(next, false, pageScopedFloorProof, pageScopedFloorProof ? convergedFloors : null);
      applied = convergedPlan;
    } catch (error) {
      if (!(error instanceof ExactConvergenceError)) throw error;
      // Never return a pass without a push it requires.
      throw new LayoutInvariantError(
        'NON_CONVERGENCE',
        error.reason === 'cycle'
          ? 'Text-frame carry repeated an exact-state cycle'
          : `Text-frame carry reached the operational pass limit ${anchorPassLimit}`,
      );
    }
  }
}

/** The carried frames of `applied` that were placed at their carried
 * position on their carried page and flow domain in `pass`. */
function keptFrameCarries(
  applied: ReadonlyMap<string, PageWrapDestination> | null,
  pass: BodyPaginationPassResult,
): Map<string, PageWrapDestination> {
  const kept = new Map<string, PageWrapDestination>();
  if (!applied) return kept;
  for (const [key, destination] of applied) {
    if (destination.kind === 'frame-deferral') {
      kept.set(key, destination);
      continue;
    }
    if (destination.kind !== 'frame') continue;
    const observed = pass.frameObservations.find((observation) => observation.carry.key === key);
    if (observed?.carry.frozen === true
      && observed.pageIndex === destination.pageIndex
      && observed.flowDomainId === destination.flowDomainId) {
      kept.set(key, destination);
    }
  }
  return kept;
}

/** `applied` plus the first uncarried frame of each frame run whose exclusion
 * meets earlier content of its page in `pass`, or null when there is none. */
function frameCarryPlan(
  pass: BodyPaginationPassResult,
  applied: ReadonlyMap<string, PageWrapDestination>,
  everCarried: Set<string>,
): Map<string, PageWrapDestination> | null {
  const plan = new Map(applied);
  const kept = keptFrameCarries(applied, pass);
  for (const [key, destination] of applied) {
    if (destination.kind === 'frame' && !kept.has(key)) plan.delete(key);
  }
  const runs = new Set<string>();
  let added = false;
  for (const observation of pass.frameObservations) {
    const { carry } = observation;
    if (carry.frozen || !observation.meetsEarlierContent || runs.has(carry.runKey)) continue;
    runs.add(carry.runKey);
    if (everCarried.has(carry.key)) continue;
    everCarried.add(carry.key);
    plan.set(carry.key, Object.freeze({
      kind: 'frame',
      occurrenceId: carry.key,
      paragraphSource: carry.paragraphSource,
      pageIndex: observation.pageIndex,
      flowDomainId: observation.flowDomainId,
      carry: Object.freeze({ ...carry, frozen: false }),
    }));
    added = true;
  }
  // A frame run lands in the flow domain of its anchor paragraph: when the
  // anchor started in a later one, the frames move on from where they were.
  for (const observation of pass.frameAnchorObservations) {
    if (!observation.framesAfterContent
      || (observation.anchorPageIndex === observation.framesPageIndex
        && observation.anchorFlowDomainId === observation.framesFlowDomainId)) continue;
    const key = frameDeferralKey(
      observation.runKey, observation.framesPageIndex, observation.framesFlowDomainId,
    );
    if (plan.has(key)) continue;
    plan.set(key, Object.freeze({
      kind: 'frame-deferral',
      occurrenceId: key,
      runKey: observation.runKey,
      pageIndex: observation.framesPageIndex,
      flowDomainId: observation.framesFlowDomainId,
    }));
    added = true;
  }
  return added ? plan : null;
}

function frameDeferralKey(runKey: string, pageIndex: number, flowDomainId: string): string {
  return `frame-deferral|${runKey}|${pageIndex}|${flowDomainId}`;
}

/** Lowest page index holding a frame a carry would move text on. */
function firstFrameCarryPage(pass: BodyPaginationPassResult): number {
  let first = Number.POSITIVE_INFINITY;
  for (const observation of pass.frameObservations) {
    if (!observation.carry.frozen && observation.meetsEarlierContent) {
      first = Math.min(first, observation.pageIndex);
    }
  }
  return first;
}

function continuousBalanceBoundaries(input: BodyLayoutInput): readonly Readonly<{
  outgoingSectionOccurrenceId: string;
  incomingSectionOccurrenceId: string;
}>[] {
  const boundaries: Array<Readonly<{
    outgoingSectionOccurrenceId: string;
    incomingSectionOccurrenceId: string;
  }>> = [];
  let outgoing = input.initialSection;
  for (const entry of input.sequence) {
    if (entry.kind !== 'begin-section') continue;
    if (entry.section.startType === 'continuous') {
      boundaries.push(Object.freeze({
        outgoingSectionOccurrenceId: outgoing.sectionOccurrenceId,
        incomingSectionOccurrenceId: entry.section.sectionOccurrenceId,
      }));
    }
    outgoing = entry.section;
  }
  return Object.freeze(boundaries);
}

const betweenPassesByInput = new WeakMap<BodyLayoutInput, ReadonlySet<string>>();

/** The sections whose columns are balanced between whole passes. Every pass
 * settles the other balances anew on its own pages, around the anchors it was
 * given. But a floating table that the plan registers in one column
 * (pageAnchorDestinationPlan) has its column from the balanced pass: the next
 * one, before its balance, does not count the lines beside it. And a text
 * frame has the place that the pass before found for it (frameCarryPlan),
 * which the columns of its section move. */
function sectionsBalancedBetweenPasses(input: BodyLayoutInput): ReadonlySet<string> {
  let sections = betweenPassesByInput.get(input);
  if (!sections) {
    const found = new Set<string>();
    const placedTables = pagePlacedTables(input);
    let { sectionOccurrenceId } = input.initialSection;
    for (const entry of input.sequence) {
      if (entry.kind === 'begin-section') ({ sectionOccurrenceId } = entry.section);
      else if (entry.kind === 'body-block' && (entry.block.kind === 'table'
        ? entry.block.pageOwnedFloatingTable && !placedTables.has(sourceKey(entry.block.source))
        : entry.block.framed !== undefined)) found.add(sectionOccurrenceId);
    }
    betweenPassesByInput.set(input, sections = found);
  }
  return sections;
}

function sharedContinuousBoundaryPage(
  layout: DocumentLayout,
  outgoingSectionOccurrenceId: string,
  incomingSectionOccurrenceId: string,
) {
  for (const page of layout.pages) {
    for (let index = 0; index + 1 < page.sectionRegions.length; index += 1) {
      const outgoing = page.sectionRegions[index]!;
      const incoming = page.sectionRegions[index + 1]!;
      if (outgoing.sectionOccurrenceId === outgoingSectionOccurrenceId
        && incoming.sectionOccurrenceId === incomingSectionOccurrenceId) {
        return Object.freeze({ page, outgoing });
      }
    }
  }
  return null;
}

function* paginateBodyWithColumnBalancingSteps(
  input: BodyLayoutInput,
  services: LayoutServices,
  options: LayoutOptions,
  reserves: readonly HeaderFooterReserve[],
  publisher?: BodyPagePublisher,
  seedPlan?: ReturnType<typeof pageAnchorDestinationPlan>,
  pageScoped = false,
): PaginationSteps<BodyPaginationPassResult> {
  let plan: BodyBalancePlan = new Map();
  const compat = input.compat ?? DEFAULT_DOCX_COMPAT_PROFILE;
  let lastBodyEntry = input.sequence.length - 1;
  while (lastBodyEntry >= 0 && input.sequence[lastBodyEntry]!.kind !== 'body-block'
    && input.sequence[lastBodyEntry]!.kind !== 'adjacent-table-group') lastBodyEntry--;
  const terminalBodyPage = (layout: DocumentLayout) => {
    for (let index = layout.pages.length - 1; index >= 0; index--) {
      if (layout.pages[index]!.layers.body.length > 0) return layout.pages[index];
    }
    return undefined;
  };
  const seedPublisher = publisher && compat.pageWideEndnoteArea && (input.endnoteIds?.length ?? 0) > 0
    ? {
        get publishedPages() { return publisher.publishedPages; },
        get failed() { return publisher.failed; },
        publish(pass: BodyPaginationPassResult, processedEntries: number, limit: number, noteLimit?: NotePublicationLimit) {
          const terminal = processedEntries > lastBodyEntry
            ? terminalBodyPage(pass.layout)?.pageIndex : undefined;
          publisher.publish(pass, processedEntries, terminal === undefined ? limit : Math.min(limit, terminal), noteLimit);
        },
      } : publisher;
  let pass: BodyPaginationPassResult | null = yield* paginateBodyWithAnchorConvergenceSteps(
    input,
    services,
    options,
    reserves,
    plan,
    seedPublisher,
    seedPlan,
    pageScoped,
  );
  const betweenPasses = sectionsBalancedBetweenPasses(input);
  for (const boundary of continuousBalanceBoundaries(input)) {
    if (pass.balances && !betweenPasses.has(boundary.outgoingSectionOccurrenceId)) continue;
    const target: ReturnType<typeof continuousBalanceTarget> = continuousBalanceTarget(input, pass, boundary);
    if (target === null) continue;
    const nextPlan = new Map(plan);
    nextPlan.set(boundary.outgoingSectionOccurrenceId, target);
    plan = nextPlan;
    // The rebalanced pass reads only the balance plan and the accepted anchor
    // plan of this one. Release this pass before the next one builds so two
    // whole layouts are never live at once.
    const anchorPlan = pageAnchorDestinationPlan(pass.layout, pagePlacedTables(input));
    const scoped = pageScopedFloorProofPasses.has(pass);
    pass = null;
    pass = yield* paginateBodyWithAnchorConvergenceSteps(
      input,
      services,
      options,
      reserves,
      plan,
      undefined,
      anchorPlan,
      scoped,
    );
  }
  if (compat.pageWideEndnoteArea && pass.endnoteLayoutsByPage.size > 0) {
    const terminal = terminalBodyPage(pass.layout);
    const region = terminal?.sectionRegions.at(-1);
    if (terminal && region && region.flowDomainIds.length > 1) {
      const nextPlan = new Map(pass.balances ?? plan);
      nextPlan.set(region.sectionOccurrenceId, Object.freeze({ pageIndex: terminal.pageIndex,
        targetPt: exactRetainedColumnBalanceTarget(input, pass.allocations, terminal, region),
      }));
      const anchorPlan = pageAnchorDestinationPlan(pass.layout, pagePlacedTables(input));
      const scoped = pageScopedFloorProofPasses.has(pass);
      pass = null;
      pass = yield* paginateBodyWithAnchorConvergenceSteps(input, services, options, reserves,
        nextPlan, undefined, anchorPlan, scoped);
    }
  }
  return pass;
}

/** The exact column-balance target one continuous boundary adds to the plan,
 * or null when the pass leaves nothing to balance there. */
function continuousBalanceTarget(
  input: BodyLayoutInput,
  pass: Pick<BodyPaginationPassResult, 'layout' | 'allocations'>,
  boundary: ReturnType<typeof continuousBalanceBoundaries>[number],
): Readonly<{ pageIndex: number; targetPt: number }> | null {
  const baseline = sharedContinuousBoundaryPage(
    pass.layout,
    boundary.outgoingSectionOccurrenceId,
    boundary.incomingSectionOccurrenceId,
  );
  if (baseline === null || baseline.outgoing.flowDomainIds.length < 2) return null;
  // WORD_NEXT_COLUMN_SECTION_UNBALANCED: a nextColumn section that holds only
  // the columns left beside the section before it.
  if (baseline.outgoing.flowDomainIds.length < baseline.outgoing.section.columns.length) return null;
  const pageIndex = baseline.page.pageIndex;
  const targetPt = exactRetainedColumnBalanceTarget(
    input,
    pass.allocations,
    baseline.page,
    baseline.outgoing,
  );
  return Object.freeze({ pageIndex, targetPt });
}

/** Compose one retained pass through the authoritative layout-to-paint
 * boundary. Progressive snapshots carry only endnote occurrences whose
 * physical owner has already been fixed by the pagination pass. */
function composeBodyPaginationResult(
  pass: BodyPaginationPassResult,
  input: BodyLayoutInput,
  owners: ReadonlyMap<string, BodySectionLayoutInput>,
  options: LayoutOptions,
  includeDocumentEndnotes: boolean,
  references?: readonly ReferenceResults[],
): DocumentLayout {
  const bodyComposed = composeCanonicalSectionFlow(
    pass.layout,
    pass.session,
    pass.allocations,
  );
  const noteLayoutSettings = input.noteLayoutSettings ?? Object.freeze({
    footnotePosition: 'pageBottom',
    endnotePosition: 'docEnd',
  });
  const pageStories = composePageStories(
    bodyComposed,
    pass.pageStoryContexts,
    pass.session,
    owners,
    pass.footnoteLayoutsByPage,
    pass.endnoteLayoutsByPage,
    input.pageObjects,
    input.pageBackground?.story ?? null,
    (input.compat ?? DEFAULT_DOCX_COMPAT_PROFILE).headerFooterDisplayedExtent,
    references,
  );
  // Section-scoped beneathText is supported outside per-column note bands.
  // Each retained footnote is
  // diagnosed with the position of the section holding its reference (a
  // continued note keeps its reference's section from an earlier page).
  const positions = sessionFootnotePositions.get(pass.session);
  const unsupportedPositions = new Set<string>();
  const sectionPositions = input.noteLayoutSettings?.sectionFootnotePositions;
  const unsupported = (position: string) => position !== 'pageBottom'
    && (position !== 'beneathText' || sectionPositions === undefined);
  if (positions && [...positions.values()].some(unsupported) && pass.footnoteLayoutsByPage.size > 0) {
    const referenceSections = new Map<string, string>();
    for (const page of pageStories.pages) {
      const sectionByFlow = new Map(page.sectionRegions.flatMap((region) =>
        region.flowDomainIds.map((id) => [id, region.sectionOccurrenceId] as const)));
      for (const block of page.layers.body) {
        const section = sectionByFlow.get(block.flowDomainId);
        if (section === undefined || (block.kind !== 'paragraph' && block.kind !== 'table')) continue;
        for (const id of footnoteIdsInRetainedSlice(block)) {
          if (!referenceSections.has(id)) referenceSections.set(id, section);
        }
      }
    }
    for (const page of pageStories.pages) {
      for (const note of page.layers.notes) {
        if (note.kind !== 'note' || note.source.story !== 'footnote') continue;
        const section = referenceSections.get(note.source.storyInstance) ?? page.sectionRegions.at(-1)?.sectionOccurrenceId;
        const position = (section && positions.get(section)) ?? noteLayoutSettings.footnotePosition;
        if (unsupported(position)) unsupportedPositions.add(position);
      }
    }
  }
  if (beneathTextColumnBandFallbacks.has(pass.session)) unsupportedPositions.add('beneathText');
  const composed = [...unsupportedPositions].reduce((layout, position) =>
    appendUnsupportedNotePositionDiagnostic(layout, 'footnote', position, 'pageBottom'), pageStories);
  const authoredEndnoteIds = includeDocumentEndnotes
    ? [...pass.endnoteLayoutsByPage.values()].flatMap(notes => notes.map(note => note.source.storyInstance)) : [];
  const withEndnotes = authoredEndnoteIds.length > 0
    && noteLayoutSettings.endnotePosition !== 'docEnd'
    ? appendUnsupportedNotePositionDiagnostic(
        composed,
        'endnote',
        noteLayoutSettings.endnotePosition,
        'docEnd',
      )
    : composed;
  const sourceDiagnostics = input.parserDiagnostics ?? [];
  const withParserDiagnostics = sourceDiagnostics.length === 0
    ? withEndnotes
    : Object.freeze({
        ...withEndnotes,
        diagnostics: Object.freeze([
          ...sourceDiagnostics,
          ...withEndnotes.diagnostics,
        ]),
      });
  const finalized = Object.freeze({
    ...withParserDiagnostics,
    // §17.2.1 document background, excluding empty section padding.
    pages: Object.freeze(withParserDiagnostics.pages.map((page) => withPageBackground(
      finalizePageBookmarkStarts(page),
      pass.pageStoryContexts[page.pageIndex]?.sectionBlank ? null : input.pageBackground,
    ))),
  });
  const withChangeBars = options.showTrackedChanges === true
    ? attachTrackChangeBars(finalized)
    : finalized;
  return withChangeBars as DocumentLayout;
}

/**
 * Lay out the whole body, suspendable between body entries.
 *
 * `paginateBody` drives this to completion synchronously; the async driver in
 * `body-paginator-async.ts` spreads it across event-loop turns. Both run this
 * one implementation, so a progressive layout cannot diverge from a blocking
 * one.
 */
export function* paginateBodySteps(
  input: BodyLayoutInput,
  services: LayoutServices,
  options: LayoutOptions,
  observer?: BodyPaginationObserver,
): PaginationSteps<DocumentLayout> {
  // The one place where a layout variant takes its view's blocks: a final view
  // with a source of its own (final-view-source.ts) is laid out from it.
  const viewServices = layoutViewServices(services, options.showTrackedChanges);
  const finalView = viewServices === services ? undefined : layoutSourceStoreOf(viewServices)!;
  if (finalView) {
    services = viewServices;
    input = finalView.bodyLayoutInput;
  }
  const maxPages = bodyLayoutPageLimit(layoutLimitScaleOf(services));
  let policy = new NoteOverflowPolicy();
  // Recovery is one transaction through composition and final validation.
  // Every escaping failure preserves the exact rejection captured by its gate.
  const acquire = function* (
    input: BodyLayoutInput,
    documentServices: LayoutServices,
    observer?: BodyPaginationObserver,
  ): PaginationSteps<DocumentLayout> {
    // Every convergence pass and its field-acquisition service views share this
    // private memo, while a later variant/document pagination starts fresh.
    const services = createParagraphAcquisitionCacheServicesView(documentServices);
    attachNoteOverflowPolicy(services, policy);
    const owners = ownerMap(input);
    const styleReferences = createStyleReferences(layoutSourceStoreOf(services));
    let publishedPages = 0;
    let publicationFailed = false;
    const publisher: BodyPagePublisher | undefined = observer
      ? {
          get publishedPages() { return publishedPages; },
          get failed() { return publicationFailed; },
          publish: (pass, processedEntries, pageIndexLimit, noteLimit) => {
            // The live page still owns the transition edge: section-region and
            // page-final composition can change when the following page opens.
            // It is never published, and the pass-level rule may bound the
            // prefix further (see `anchorStablePageLimit`).
            const candidate = Math.min(pageIndexLimit, livePageIndex(pass));
            const limit = noteLimit ? noteLimit(candidate) : candidate;
            const count = pass.layout.pages.findIndex((page) => page.pageIndex >= limit);
            if (count <= publishedPages) return;
            try {
              const composed = composeBodyPaginationResult(pass, input, owners, options, false,
                styleReferences?.of(pass.layout));
              // This publication is deliberately provisional: header/footer and
              // pagination-field convergence may replace it, and consumers
              // receive `exact:false`.
              const publishable = Object.freeze({
                ...composed,
                pages: Object.freeze(composed.pages.slice(0, count)),
              }) as DocumentLayout;
              observer.onPages(finalView ? finalViewLayout(publishable, finalView) : publishable, processedEntries);
              publishedPages = count;
            } catch {
              // A provisional snapshot is best-effort. The same live pagination
              // session remains authoritative and must be allowed to finish.
              publicationFailed = true;
            }
          },
        }
      : undefined;
    const numbering = input.noteLayoutSettings;
    const footnoteEachPage = numbering?.footnoteNumbering?.restart === 'eachPage'
      || (numbering?.sectionNoteNumbering ?? []).some((section) => section.footnote.restart === 'eachPage');
    const footnoteNumbering = footnoteEachPage ? createFootnoteNumberingPagination() : undefined;
    const compat = input.compat ?? DEFAULT_DOCX_COMPAT_PROFILE;
    const notePages = liftsFootnotes(input) ? new Set<number>() : undefined;
    const references = createPageReferences(layoutSourceStoreOf(services));
    let seed: BodyPaginationPassResult | null = yield* paginateBodyWithColumnBalancingSteps(
      input, services, options, [], publisher,
    );
    const referencesChanged = Object.keys(references?.(seed.layout) ?? {}).length > 0;
    // The header texts that first gave the reserves of the pass. A pass that
    // measures the same reserves again is the last one, whatever its texts; one
    // that returns to older reserves with other texts repeats no state.
    let headerTexts: { measured: string; texts: unknown } | undefined;
    const convergence = convergeHeaderFooterReserveSteps<
      BodyPaginationPassResult,
      number,
      ReserveRepaginationCarry
    >(seed, {
      measure: (pass) => headerFooterReserves(pass, compat.headerFooterDisplayedExtent, notePages,
        styleReferences?.next(pass.layout)),
      // A repagination reads only these facts of the pass before it (besides
      // the measured reserves). Carrying them, rather than the pass, lets that
      // pass's whole layout and pagination session be collected while the next
      // one is built.
      carry: (pass) => Object.freeze({
        fieldContexts: paginationFieldPageContexts(pass.layout),
        footnoteNumbering: footnoteNumbering?.feedback,
        references: references?.(pass.layout),
        pageStoryReferences: styleReferences?.next(pass.layout),
        // Page-owned tables need one geometry-discovery pass and one exclusion
        // pass. Reuse the accepted geometry for this later reserve iteration
        // when stable; changed ownership still runs exact convergence anew.
        anchorPlan: pageAnchorDestinationPlan(pass.layout, pagePlacedTables(input)),
        pageScopedFloorProof: pageScopedFloorProofPasses.has(pass),
      }),
      repaginate: function* reserveRepagination(reserves, carried) {
        const contexts = carried.fieldContexts;
        const iterationServices = createFieldAcquisitionServicesView(services, {
          totalPages: contexts.length,
          resolveDestinationPage: (pageIndex) => contexts[pageIndex],
          ...(carried.footnoteNumbering ? { footnoteNumbering: carried.footnoteNumbering } : {}),
          ...(carried.references ? { references: carried.references } : {}),
          ...(carried.pageStoryReferences ? { pageStoryReferences: carried.pageStoryReferences } : {}),
        });
        const refine = function* (pageScoped: boolean) {
          let observed = reserves;
          const openingObservations = new Set<string>();
          // Retry the same algorithm with actual opening observations. Bound retries
          // by the page ceiling, retain only recent exact identities, and share the
          // original hard miss ledger. Completed-pass exact reserve, field and anchor
          // convergence remains unchanged. A fixed small retry cap would reject
          // documents with many independent first/default section boundaries.
          for (let refinement = 0; refinement < maxPages; refinement++) {
            const fingerprint = JSON.stringify(observed);
            if (openingObservations.has(fingerprint)) throw new LayoutInvariantError('NON_CONVERGENCE', 'Opened page reserve observations did not converge');
            openingObservations.add(fingerprint);
            if (openingObservations.size > MAX_OPENED_RESERVE_IDENTITIES) {
              openingObservations.delete(openingObservations.values().next().value!);
            }
            try {
              return yield* paginateBodyWithColumnBalancingSteps(
                input, iterationServices, options, observed, undefined, carried.anchorPlan,
                pageScoped,
              );
            } catch (error) {
              if (!(error instanceof OpenedPageReserveObservation)) throw error;
              observed = error.reserves;
            }
          }
          throw new LayoutInvariantError('NON_CONVERGENCE', 'Opened page reserve observation refinement limit exceeded');
        };
        if (carried.pageScopedFloorProof) return yield* refine(true);
        try {
          return yield* refine(false);
        } catch (error) {
          // #2012: the reserve run can alternate on page-table floors that the
          // strict proof never settles even though the reserve-free run did.
          // Only a run that would otherwise fail retries with the page-scoped
          // proof, so every converging layout is unchanged.
          if (!(error instanceof LayoutInvariantError) || error.code !== 'NON_CONVERGENCE') throw error;
          return yield* refine(true);
        }
      },
      identity: (pass, reserves, passesRemaining) => {
        const contexts = paginationFieldPageContexts(pass.layout);
        if (styleReferences) {
          const measured = JSON.stringify(reserves);
          if (measured !== headerTexts?.measured) headerTexts = { measured, texts: styleReferences.next(pass.layout) };
        }
        const fields = references || styleReferences
          ? [contexts, references?.(pass.layout) ?? null, headerTexts?.texts ?? null] : contexts;
        return footnoteNumbering
          ? [fields, footnoteNumbering.observe(pass.layout, pass.session.eachPageFootnoteNumbers, [fields, reserves], passesRemaining)]
          : fields;
      },
      seedDrawings: seed.headerDrawingsByPage,
      // A document whose PAGEREF results already name our pages needs no
      // other pass.
      requiresConvergence: seed.session.hasPaginationFields || footnoteEachPage || referencesChanged,
      limit: scaleInternalLimit(DEFAULT_RESERVE_PASS_LIMIT, layoutLimitScaleOf(services)),
    });
    seed = null;
    const converged = (yield* convergence).result;
    // Texts that did not settle (settlingTexts) can name a paragraph of another
    // page. A page shows its own texts where they need no more room than those
    // that its body was laid out for.
    let storyTexts = styleReferences?.next(converged.layout);
    const ownTexts = styleReferences?.of(converged.layout);
    if (storyTexts && JSON.stringify(ownTexts) !== JSON.stringify(storyTexts)) {
      const [own, reserved] = [ownTexts, storyTexts].map((texts) =>
        headerFooterReserves(converged, compat.headerFooterDisplayedExtent, notePages, texts));
      storyTexts = storyTexts.map((text, index) => {
        const [needed, room] = [own![index], reserved![index]];
        return needed && room && needed.top <= room.top && needed.bottom <= room.bottom
          && JSON.stringify(needed.tableExclusions) === JSON.stringify(room.tableExclusions)
          && JSON.stringify(needed.drawingExclusions) === JSON.stringify(room.drawingExclusions) ? ownTexts![index]! : text;
      });
    }
    const layout = composeBodyPaginationResult(converged, input, owners, options, true, storyTexts);
    return finalView ? finalViewLayout(layout, finalView) : layout;
  };
  // Moving placed lines for a float feeds the placement of the floats that
  // follow them, so a body can cycle that has a layout without those rules.
  // Only a body that would otherwise fail is laid out without them.
  // The rejection of a note is reported although recovery went on after it, so
  // the failure that then ended the attempt is given as its cause.
  const withFinalFailure = (reported: unknown, ended: unknown): unknown => {
    if (reported !== ended && reported instanceof Error) reported.cause ??= ended;
    return reported;
  };
  const acquireConverging = function* (): PaginationSteps<DocumentLayout> {
    let body = input;
    // One attempt only is observed: the pages published so far stay until the
    // exact layout.
    for (let observed = observer; ; observed = undefined) {
      try {
        return yield* acquire(body, services, observed);
      } catch (caught) {
        const error = policy.errorForAttempt(caught);
        const unsettled = caught instanceof LayoutInvariantError && caught.code === 'NON_CONVERGENCE';
        const compat = withoutFloatMoves(body.compat ?? DEFAULT_DOCX_COMPAT_PROFILE);
        // The failure that is reported may be the earlier rejection of a note
        // (errorForAttempt). What decides here is the one that ended the attempt.
        if (!compat || !unsettled) throw withFinalFailure(error, caught);
        const attempt = bodiesAtStoryTables.get(body);
        body = Object.freeze({ ...body, compat });
        bodiesWithoutFloatMoves.add(body);
        if (attempt) bodiesAtStoryTables.set(body, attempt);
        policy = new NoteOverflowPolicy();
      }
    }
  };
  try {
    return (yield* assertAndDeepFreezeDocumentLayoutSteps(yield* acquireConverging())) as DocumentLayout;
  } catch (error) {
    throw withFinalFailure(policy.errorForAttempt(error), error);
  }
}

export function paginateBody(
  input: BodyLayoutInput,
  services: LayoutServices,
  options: LayoutOptions,
): DocumentLayout {
  return drainPagination(paginateBodySteps(input, services, options));
}

/** Re-acquisitions one host-float bottom-margin plan may take. */
const HOST_FLOAT_PLAN_ATTEMPTS = 16;
