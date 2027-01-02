import { scaleInternalLimit } from '@silurus/ooxml-core/worker';
import {
  blockNeedsPageOrigin,
  hasPagePlacedContent,
  layoutTableFragment,
  markWithoutNestedPageOrigins,
  needsNestedPageOrigins,
  rowNeedsPageOrigins,
  shareRotatedCellReacquisition,
  type RetainedTableAcquisition,
} from './table-acquisition.js';
import {
  beginFloatingTablePlacementTransaction,
  floatingTableRegistryDelta,
  resolveFloatingTablePlacementInTransaction,
} from './floating-table-transaction.js';
import {
  ExactConvergenceError,
  convergeExactState,
} from './convergence.js';
import { hasEngineProvenance, sealEngineDerivedPlainData } from './plain-data.js';
import { LayoutInvariantError } from './diagnostics.js';
import { noteOverflowPolicyOf, noteRecoveryOwnerOf } from './note-overflow-policy.js';
import { layoutLimitScaleOf, paragraphAcquisitionCacheOf } from './runtime-state.js';
import { adjustForWidowOrphan } from '../line-fit-policy.js';
import { rememberCellParagraphSlice, type CellParagraphCut } from './cut-cell-paragraph.js';
import { startsLineAtSameSource } from './line-source-position.js';
import type { StoryPageFrames } from './story-page-frames.js';
import { engineContinuation, paragraphInSplitRow, sliceParagraphLayout } from './paragraph-slice.js';
import {
  continuesMergeFromAbove,
  laidOutTableTracks,
  layoutTable,
  leadingHeaderCount,
  measureTableCellBlockFlowHeightPt,
  tableCellFlowDiscardsContainment,
  mergeEndRow,
  projectedMergeRole,
  tablePrefixTracks,
  tableRowBoundaryFootprintsPt,
  tableRowRuleInsetsPt,
  type TablePrefixTracks,
} from './table.js';
import { tableCellBlockPlacement } from './table-cell-placement.js';
import { footnoteIdsInRetainedSlice, refersToFootnote } from './note-reference-ownership.js';
import {
  tableFragmentPastBandPt,
  wordCutsMergedCellsBetweenRows,
  wordOverBandExactRow,
  wordOverPageCantSplitRow,
  WORD_CELL_OWNED_ANCHOR_PAGE_CUT,
  wordFloatingTableTallRow,
  wordRelocatesAuthoredHeightRowAtPageBoundary,
  wordRelocatesParallelParagraphRowCut,
  wordGridFramePreservesEmptyCarrierReference,
} from './table-compatibility.js';
import type {
  FlowBlockPlacement,
  FloatRegistryDeltaPt,
  FloatRegistryEntryPt,
  FloatRegistrySnapshotPt,
  FloatingTablePlacementLayout,
  FloatingTableReferenceFramesPt,
  LayoutRect,
  LayoutServices,
  ParagraphLayout,
  ResolvedFloatingTablePlacementLayout,
  TableCellBlockInput,
  TableCellLayout,
  TableCellLayoutInput,
  TableCellVerticalMode,
  TableLayout,
  TableLayoutInput,
  TableRowLayout,
  TableRowLayoutInput,
} from './types.js';

export type TableFragmentOwnership = 'source' | 'repeated-header';

export type BlockContinuationRange =
  | Readonly<{
      kind: 'paragraph';
      blockIndex: number;
      lineStart: number;
      lineEnd: number;
    }>
  | Readonly<{
      kind: 'nested-table';
      blockIndex: number;
      childFragmentIndex: number;
    }>
  | Readonly<{
      kind: 'whole';
      blockIndex: number;
    }>;

export interface TableCellFragmentLayout extends TableCellLayout {
  readonly contentRanges: readonly BlockContinuationRange[];
}

export interface TableRowFragmentLayout extends TableRowLayout {
  readonly logicalRowIndex: number;
  readonly fragmentIndex: number;
  readonly ownership: TableFragmentOwnership;
  readonly occurrenceId: string;
  readonly physicalPageIndex: number;
  readonly displayPageNumber: number;
  readonly cells: readonly TableCellFragmentLayout[];
}

export interface TableFragmentLayout extends TableLayout {
  /** Height beyond the fresh page band retained by an over-page row but
   * clipped from paint. It still occupies physical pages before a following
   * authored page break; see WORD_OVER_PAGE_CELL_BREAK_OCCUPANCY. */
  readonly unpaintedOverflowPt?: number;
  readonly rows: readonly TableRowFragmentLayout[];
  readonly floatingTables: readonly FloatingTablePlacementLayout[];
  readonly resolvedFloatingTables: readonly ResolvedFloatingTablePlacementLayout[];
  readonly resolvedFloatingTableCoordinateSpace?: FloatRegistrySnapshotPt['coordinateSpace'];
}

interface TableCellFragmentCursor {
  readonly blockIndex: number;
  readonly paragraphLineStart: number;
  readonly nestedCursor: TableFragmentCursor | null;
  readonly nestedFragmentIndex: number;
  /** The paragraph `paragraphLineStart` counts in: the next page can lay it out
   * in other lines (paragraphAtCut). */
  readonly cutParagraph?: ParagraphLayout;
}

/** The lines a cut paragraph goes on in. A line count holds only where the line
 * starts at the same place of the text: elsewhere it skips or repeats text, or
 * lies past the end and the table never advances. A paragraph has other lines
 * on the next page where it wrapped around a floating table (§17.4.57), which
 * stands on the page of its anchor only, where its own PAGE fields break them
 * elsewhere, where a PAGE field of any other cell gives the columns of an
 * autofit table (§17.4.52) other widths there, and where the table goes on in a
 * section column of another width (§17.6.3). In another width the rest is laid
 * out from its text position; in the same one the lines it was cut in still
 * fit, and it keeps them with their page number (library choice). */
function paragraphAtCut(
  row: TableRowLayoutInput,
  cell: TableCellLayoutInput,
  { blockIndex, paragraphLineStart, cutParagraph }:
    Pick<TableCellFragmentCursor, 'blockIndex' | 'paragraphLineStart' | 'cutParagraph'>,
  context: TableFragmentContext,
): ParagraphLayout | null {
  const block = cell.blocks[blockIndex];
  if (block?.layout.kind !== 'paragraph') return null;
  const { layout } = block;
  if (!cutParagraph || startsLineAtSameSource(layout, cutParagraph, paragraphLineStart)) return layout;
  const reacquire = context.reacquirePageDependentBlock;
  if (!reacquire
    || Math.abs(layout.flowBounds.widthPt - cutParagraph.flowBounds.widthPt) <= EPSILON_PT) return cutParagraph;
  const rest = reacquire({
    ...pageDependentBlockRequest(row, cell, block, 'source', context),
    cut: { paragraph: cutParagraph, lineStart: paragraphLineStart },
  });
  return rest.kind === 'paragraph' ? rest : cutParagraph;
}

/** The row a continuation cursor goes on with (paragraphAtCut). */
function rowAtCursor(
  row: TableRowLayoutInput, cursor: TableFragmentCursor, context: TableFragmentContext,
): TableRowLayoutInput {
  if (!cursor.cells.some((cell) => cell.cutParagraph)) return row;
  return {
    ...row,
    cells: row.cells.map((cell, index) => {
      const cellCursor = cursor.cells[index] ?? emptyCellCursor();
      const { blockIndex } = cellCursor;
      const kept = cellCursor.cutParagraph ? paragraphAtCut(row, cell, cellCursor, context) : null;
      if (!kept || kept === cell.blocks[blockIndex]?.layout) return cell;
      return {
        ...cell,
        blocks: cell.blocks.map((block, at) => (at === blockIndex ? { ...block, layout: kept } : block)),
      };
    }),
  };
}

export interface TableFragmentCursor {
  readonly rowIndex: number;
  readonly rowFragmentIndex: number;
  readonly cells: readonly TableCellFragmentCursor[];
  /** WORD_REPEATED_HEADER_ROW_FIELD_COPY: the physical page on which each
   * leading header row (§17.4.49) of the table placed its first occurrence
   * ({@link HeaderRowPages}). Its repeated occurrences on later pages show
   * the fields of that page. Recorded by takeTableFragment on the
   * continuation cursor (withRepeatedHeaderPages), and carried across owner
   * segments, only under TableFragmentContext.repeatedHeaderRowFields;
   * absent on the start cursor. */
  readonly headerPages?: HeaderRowPages;
  /** #2505: no mode, the page after an overflowing footnoted line
   * resumes the table without its header rows. */
  readonly omitHeaderOnce?: true;
  /** WORD_MERGED_CELL_PAGE_CUT: the vertically merged cells whose content the
   * page before `rowIndex` cut. That row holds what they have left
   * (carriedMergeSource), and `cells` counts from there. */
  readonly mergedCells?: readonly MergedCellCarry[];
}

/** Where a vertically merged cell (§17.4.84) goes on after a page cut: its
 * grid columns, and the position in the blocks of the cell that opens it. */
interface MergedCellCarry {
  readonly columnStart: number;
  readonly columnSpan: number;
  readonly blockIndex: number;
  readonly paragraphLineStart: number;
  /** As in a cell cursor. */
  readonly cutParagraph?: ParagraphLayout;
}

/**
 * WORD_REPEATED_HEADER_ROW_FIELD_COPY: the leading header rows whose first
 * occurrence starts on one page, from `fromLogicalRowIndex` up to (not
 * including) `toLogicalRowIndex`. The record of the rows placed before it is held
 * outside the object (headerRowPagesBefore), so a record is appended in
 * constant work and shared by every later cursor, and no walk of a cursor
 * descends the history. Header rows are placed in order, so the records
 * ascend.
 */
export interface HeaderRowPages {
  readonly fromLogicalRowIndex: number;
  readonly toLogicalRowIndex: number;
  readonly physicalPageIndex: number;
}

const headerRowPagesBefore = new WeakMap<HeaderRowPages, HeaderRowPages>();

/** The records of a history in ascending order, built once per history when
 * a repeated header row first reads it. */
const headerRowPageIndexes = new WeakMap<HeaderRowPages, readonly HeaderRowPages[]>();

/** The page of the first occurrence of a leading header row. */
function headerRowFirstPage(pages: HeaderRowPages, logicalRowIndex: number): number | undefined {
  let ordered = headerRowPageIndexes.get(pages);
  if (!ordered) {
    const records: HeaderRowPages[] = [];
    for (let record: HeaderRowPages | undefined = pages; record; record = headerRowPagesBefore.get(record)) {
      records.push(record);
    }
    ordered = Object.freeze(records.reverse());
    headerRowPageIndexes.set(pages, ordered);
  }
  // The last record that starts at or before the row.
  let low = 0;
  let high = ordered.length;
  while (low < high) {
    const middle = (low + high) >> 1;
    if (ordered[middle]!.fromLogicalRowIndex <= logicalRowIndex) low = middle + 1;
    else high = middle;
  }
  const record = low === 0 ? undefined : ordered[low - 1]!;
  return record && logicalRowIndex < record.toLogicalRowIndex ? record.physicalPageIndex : undefined;
}

export interface TableFragmentPageContext {
  readonly physicalPageIndex: number;
  readonly displayPageNumber: number;
  readonly occurrenceId: string;
}

export interface PageDependentTableBlockRequest {
  readonly logicalRowIndex: number;
  readonly logicalCellIndex: number;
  readonly sourceBlockIndex: number;
  readonly ownership: TableFragmentOwnership;
  readonly page: TableFragmentPageContext;
  /** Set for a paragraph of a repeated header row whose first occurrence is
   * on another physical page: its PAGE fields take that page's number
   * (WORD_REPEATED_HEADER_ROW_FIELD_COPY). */
  readonly fieldPageIndex?: number;
  readonly acquired: ParagraphLayout | TableLayout;
  readonly verticalCellMode?: TableCellVerticalMode;
  /** That cell is in a row of exact height. */
  readonly verticalCellExactRow?: true;
  /** The cell's TableCellLayoutInput.anchorCellContentHeightPt. */
  readonly anchorCellContentHeightPt?: number | null;
  /** The cell's TableCellLayoutInput.splitRowFragment. */
  readonly splitRowFragment?: true;
  /** Anchor-local point-space exclusions used by final-frame nested floats. */
  readonly floatingTableExclusions?: readonly Readonly<{
    xPt: number;
    yPt: number;
    widthPt: number;
    heightPt: number;
  }>[];
  /** The page translation the paragraph's host flow receives on this page
   * (ParagraphAcquisitionOptions.hostFlowPageTranslationPt), stated by the
   * table's page placement for a cell paragraph whose text boxes hold
   * page-placed content. */
  readonly hostFlowPageTranslationPt?: Readonly<{ xPt: number; yPt: number; cellContentTopPt?: number }>;
  readonly paragraphAnchorReferenceDeltaPt?: number;
  /** Only the text after this cut is laid out, in the width of `acquired`,
   * and joined to the lines above it (joinCutParagraph). */
  readonly cut?: CellParagraphCut;
}

export interface TableFragmentContext {
  readonly availableHeightPt: number;
  /** Set only on the retry of a pass whose `cutsInPlace` row was admitted
   * whole but overflowed by the fragment's appended bottom rule: that input
   * row is cut (selection of a whole row ignores the rule; a cut reserves
   * it). */
  readonly cutRowIndex?: number;
  /** The fragment ends before this input row (WORD_KEEP_NEXT_ROW). */
  readonly breakBeforeRowIndex?: number;
  /** WORD_KEEP_NEXT_ROW: rows are kept with the next one; `movesTable` where
   * the page holds something above the table, `leavesPage` where rows longer
   * than a column leave the page. In-flow body tables only. */
  readonly keepNextRows?: Readonly<{ movesTable: boolean; leavesPage: boolean }>;
  readonly freshPageHeightPt: number;
  readonly placement: FlowBlockPlacement;
  readonly services: LayoutServices;
  readonly compatibility: 'word' | 'standard';
  /** WORD_FLOATING_TABLE_TALL_ROW, for the rows of a floating table of the
   * body itself, not for the tables in its cells. */
  readonly floatingTallRow?: 'continue' | 'whole';
  /** Note admission may measure/retain the first indivisible cell unit even
   * beyond a fresh band. Following cell content still gets a continuation. */
  readonly oversizedCellPolicy?: 'overflow-first-unit';
  /** Set by takeTableFragment only, from the cursor
   * (TableFragmentCursor.headerPages): the first pages of the leading
   * header rows, read when a repeated occurrence of one is prepared on
   * another page (repeatedHeaderFieldPage). Never inherited: a nested table
   * reads its own cursor. */
  readonly repeatedHeaderFieldPages?: HeaderRowPages;
  /** Set on a table nested, at any depth, in a repeated header row whose
   * fields show another page (nestedWholeContext): every paragraph of this
   * table shows the fields of that page, whatever row holds it
   * (WORD_REPEATED_HEADER_ROW_FIELD_COPY). Inherited by the tables nested in
   * it. */
  readonly copiedHeaderFieldPageIndex?: number;
  /** DocxCompatProfile.repeatedHeaderRowFields is `first-occurrence`
   * (WORD_REPEATED_HEADER_ROW_FIELD_COPY), passed by every body table path
   * (body-table-measurement.ts repeatedHeaderRowFieldPolicy), and not
   * inherited by nested fragments (nestedTableFragmentContext), which repeat
   * no header row. Absent (a note table, an OpenDocument model): a repeated
   * header row shows the fields of its own page, and no cursor carries the
   * first page. */
  readonly repeatedHeaderRowFields?: 'first-occurrence';
  /** An ordinary in-flow body table, a group of adjacent tables (§17.4.37)
   * included, and the tables nested in it (body-table-measurement.ts
   * wordTableRowPolicies, from DocxCompatProfile.overBandCantSplitRow; a
   * floating table and a table in a note do not set it):
   * what becomes of a cantSplit row of automatic or atLeast height that no
   * band holds (WORD_OVER_PAGE_CANT_SPLIT_CLIP). `continue`: fragmented as a
   * row without cantSplit. `whole`: placed whole and unclipped, once,
   * charging the band; what the page does not show is on no page. Absent
   * (every other table context, unmeasured): clipped at the band end. */
  readonly overBandCantSplitRow?: 'continue' | 'whole';
  /** DocxCompatProfile.overBandHeaderRowMoves; absent where
   * `overBandCantSplitRow` is. */
  readonly overBandHeaderRowMoves?: boolean;
  /** Set by nestedTableFragmentContext under `overBandCantSplitRow:
   * 'continue'`: a selection that cannot advance from a fresh band returns
   * no fragment instead of failing, so the parent row decides. */
  readonly reportsNoProgress?: true;
  /** Set by nestedTableFragmentContext before compatibility mode 15
   * (WORD_AUTHORED_ROW_HEIGHT_PAGE_BOUNDARY). */
  readonly nestedBeforeMode15?: true;
  /** Set by takeTableFragmentPass for a second pass where the first could
   * not advance from a fresh band, and inherited by the tables nested in
   * it: a row none of whose cells has anything left to select is then
   * selected (partialRow, #2609). Absent on every other pass, so a row that
   * can wait for the row holding it to move keeps waiting. */
  readonly selectsRowsWithoutUnits?: true;
  /** An ordinary in-flow body table (body-table-measurement.ts, from
   * DocxCompatProfile.repeatedHeaderRowAdmission): `next-unit` repeats the
   * header rows only above a next unit that fits below them
   * (WORD_REPEATED_HEADER_ROW_ADMISSION, takeTableFragment). Absent or
   * `header-rows`: they are repeated whenever they fit the band. Not passed
   * to nested tables (nestedTableFragmentContext): under the Word rules
   * they repeat no header rows (WORD_NESTED_TABLE_HEADER_ROWS_ONCE), so the
   * one table that repeats any decides. */
  readonly repeatedHeaderRowAdmission?: 'next-unit' | 'header-rows' | 'whole-row';
  /** An ordinary in-flow body table, a group of adjacent tables included,
   * and the tables nested in it (body-table-measurement.ts
   * wordTableRowPolicies, from DocxCompatProfile.overBandExactRow): a row of
   * exact height that the band left does not hold is one unit
   * (WORD_OVER_BAND_EXACT_ROW, wordOverBandExactRow). Absent (every other
   * table context, unmeasured): the row is selected as before. */
  readonly overBandExactRow?: 'unclipped' | 'band-clip';
  /** An ordinary in-flow body table, a group of adjacent tables included,
   * and the tables nested in it, on a page of one column
   * (body-table-measurement.ts wordTableRowPolicies, from
   * DocxCompatProfile.overBandCellUnit): a row whose next cell unit no fresh
   * band holds, on a band no fresh page enlarges ({@link partialRow},
   * WORD_OVER_BAND_CELL_UNIT). `unclipped` (mode 15): the unit is retained
   * alone and painted unclipped past the band, which it charges. Absent
   * (every other table context, and before mode 15): the unit is clipped at
   * the band end (LIBRARY_OVER_PAGE_TABLE_CELL_UNIT_CLIP). */
  readonly overBandCellUnit?: 'unclipped';
  /** Set by nestedTableFragmentContext with `overBandCellUnit`: a fragment
   * whose unit is painted past the band keeps its whole extent, so the row
   * around it, its rules included, encloses the unit as it does a line of its
   * own (docx-109). Only the outermost fragment charges the band alone. */
  readonly nestedInUnclippedRow?: true;
  /** Only over-capacity notes use the immutable source's cached suffix metrics. */
  readonly noteContinuation?: boolean;
  /** Recovery-only debit before immutable source scans, including cache misses.
   * Shares the note's allowance across continuations, trials and field passes. */
  readonly chargeSourceScan?: (units: number) => void;
  readonly page: TableFragmentPageContext;
  readonly floatingTableFrames?: Readonly<{
    page: FloatingTableReferenceFramesPt['page'];
    margin: FloatingTableReferenceFramesPt['margin'];
    column: FloatingTableReferenceFramesPt['text'];
  }>;
  readonly floatingTableRegistry?: FloatRegistrySnapshotPt;
  readonly finalPlacementTranslationPt?: Readonly<{ xPt: number; yPt: number }>;
  /** Initial ordinary body fragment only; never inherited by nested tables. */
  readonly paragraphAnchorReferenceDeltaPt?: number;
  /** An ordinary in-flow body table fragment in an empty body interval: a
   * header or footer covering the body area leaves this page exactly zero
   * extent (reservedBodyInterval). Set by body-table-measurement.ts
   * only; never inherited by nested tables, which are laid out whole inside
   * the row (takeTableFragment). Library policy (#2443): see
   * LIBRARY_OVER_PAGE_TABLE_CELL_UNIT_CLIP. */
  readonly emptyBodyBand?: true;
  /** An ordinary in-flow body table fragment that starts a physical page
   * whose positive body interval the page's header or footer narrows. Set by
   * body-table-measurement.ts only; never inherited by nested tables. A row
   * whose first unit that band does not hold is placed whole
   * (WORD_STORY_NARROWED_BAND_ROW_FIRST_UNIT, takeTableFragment); `clipped`
   * keeps the ordinary page-end clip for it (a fragment with footnotes) and
   * only leaves out repeated header rows the band never holds. */
  readonly narrowedBodyBand?: 'whole-row' | 'clipped';
  /** Set by takeTableFragment only, with emptyBodyBand: the flow extent the
   * whole-row fragment charges (the story-narrowed band,
   * WORD_STORY_NARROWED_BAND_ROW_FIRST_UNIT). Absent: none. */
  readonly wholeRowChargePt?: number;
  /** Set by takeTableFragment only: select the fragment without repeated
   * header rows (WORD_STORY_NARROWED_BAND_ROW_FIRST_UNIT, and header rows
   * taller than every band of the section or than a band no fresh page
   * enlarges). */
  readonly omitsRepeatedHeaders?: true;
  /** Why a fragment of this context may be returned past a band no fresh
   * page enlarges. Absent, the default for every context, the fragment is
   * clipped at the band end where its geometry is materialized
   * (materializeFragment): a flow that places fragments in page bands can
   * never admit a taller one. Only the contexts below state a reason, each
   * at the call site that builds it; tables nested in a fragment inherit
   * the answer of their host. Every caller that builds a context:
   * - body-table-measurement.ts in-flow body table (two calls): clipped;
   * - body-table-measurement.ts adjacent table group: clipped;
   * - body-table-measurement.ts floating table, its probe and the table
   *   owned by a cell: `floating-table`, a unit that no band holds is
   *   emitted once, intact;
   * - footnote-table-fragmentation.ts: `note`, note admission retains the
   *   first unit beyond the band (`oversizedCellPolicy`);
   * - emptyBodyBandRowContext: `empty-body-band`, one whole row a page in
   *   an interval of no extent, and the whole row placed past a
   *   story-narrowed band;
   * - takeStoryNarrowedPageStartFragment: `story-narrowed-whole-row`, the
   *   trial that decides whether that whole row is needed.
   * A new caller that states nothing gets the clip. One selection keeps an
   * over-band fragment without a context saying so: a cantSplit row placed
   * whole past the band (SelectedRow.wholePastBand), which materializeFragment
   * passes to tableFragmentPastBandPt as `cant-split-whole-row`. */
  readonly keepsOverBandFragment?: 'floating-table' | 'note' | 'empty-body-band' | 'story-narrowed-whole-row';
  /** An ordinary in-flow body table fragment, of one table or of a group of
   * adjacent tables (§17.4.37): a row whose authored track
   * exceeds a band that no fresh page enlarges is clipped at its end
   * ({@link partialRow}). Set by body-table-measurement.ts, and by
   * takeTableFragment for the fragment that keeps the page-end clip at a
   * story-narrowed page start; set for nested tables only through
   * clipsNestedOverBandTrack. */
  readonly clipsOverBandTrack?: true;
  /** An ordinary in-flow body table fragment that no story-narrowed page
   * start decides (body-table-measurement.ts; dropped by takeTableFragment
   * there and in an empty body interval): every table nested in it, at
   * every depth, clips an over-band authored track in its own fresh band
   * as well (clipsOverBandTrack), or the nested row would charge more than
   * any page band and the body row could never be admitted (#2501). */
  readonly clipsNestedOverBandTrack?: true;
  /** An ordinary in-flow body table fragment: a height no page of its
   * section offers as body band (the margin band, which a header or footer
   * only narrows). Repeated header rows taller than it are left out
   * (takeTableFragment), and so are those taller than a band the next page
   * does not enlarge (#2501). Set by body-table-measurement.ts; never
   * inherited by nested tables. */
  readonly pageBandBoundPt?: number;
  /** Reacquire only content whose destination page can change its geometry. */
  readonly reacquirePageDependentBlock?: (
    request: PageDependentTableBlockRequest,
  ) => ParagraphLayout | TableLayout;
  /**
   * Page placement of the page-placed content below THIS table's own cells
   * (§17.4.57 positioned tables under in-flow nested tables, text boxes whose
   * stories hold such content): the destination page frames, the table-local
   * to page translation, and re-acquisition of a cell paragraph with its page
   * translation. A nested table's context inherits it only with its own
   * translation (the nested block's page origin stated by the parent's
   * placement), never the parent's.
   */
  readonly pagePlacement?: Readonly<{
    frames: StoryPageFrames;
    translationPt: Readonly<{ xPt: number; yPt: number }>;
    reacquireParagraph: (request: PageDependentTableBlockRequest) => ParagraphLayout | TableLayout;
  }>;
}

export interface TableFragmentResult {
  readonly fragment: TableFragmentLayout | null;
  /**
   * The fragment is the table's whole layout as this occurrence acquired it:
   * every row of the table, each the occurrence's own row, none clipped, cut,
   * continued, recovered or reselected, in this table or in any table nested
   * below it. Derived from the selected rows themselves
   * ({@link SelectedRow.wholeSource}); absent for every other selection.
   *
   * It is the one proof a selection may be exchanged for its source
   * ({@link partialRow}). A fragment that does not state it is materialized
   * as selected by every row enclosing it, at every depth: what admission
   * accepted is what is laid out and painted.
   */
  readonly wholeSource?: true;
  /** The fragment is one whole row placed past a story-narrowed band
   * (WORD_STORY_NARROWED_BAND_ROW_FIRST_UNIT): it is the last content of its
   * physical page, the remaining columns included. */
  readonly placedWholePastBand?: true;
  /** The fragment ends the table on a page whose repeated header rows were
   * left out above a row of exact height (mode 15,
   * WORD_OVER_BAND_EXACT_ROW with word-repeated-header-row-admission): the
   * page ends with the table, and what follows starts the next page. */
  readonly endsPageWithoutHeaderRows?: true;
  /** The rows kept together that do not end here need more than a column:
   * they go on with the next page, not the next column (WORD_KEEP_NEXT_ROW). */
  readonly keptRowsLeavePage?: true;
  /** The fragment is clipped at the band end because a row's authored exact
   * or atLeast track exceeds every band ({@link partialRow}): the band cannot
   * place that row, and its overflow takes no further page. */
  readonly clipsAuthoredTrack?: true;
  /** The fragment ends with a cantSplit row placed whole past the band
   * (TableFragmentContext.overBandCantSplitRow `whole`). The row that holds
   * this table is placed the same way: whole, once, with no continuation. */
  readonly wholePastBand?: true;
  /** The fragment holds, at any depth, a row of exact height placed whole
   * and unclipped past its band (WORD_OVER_BAND_EXACT_ROW, `unclipped`),
   * as the first unit below the repeated header rows, if any. */
  readonly exactRowPastBand?: true;
  /** The fragment holds, at any depth, a cell unit retained alone and
   * painted unclipped past its band (WORD_OVER_BAND_CELL_UNIT). */
  readonly cellUnitPastBand?: true;
  /** The fragment ends with a footnoted row placed whole past the band below
   * repeated header rows: its notes start on the next page, where the body
   * goes on above them (WORD_REPEATED_HEADER_ROW_ADMISSION, round 3). */
  readonly defersFootnote?: true;
  /** The fragment ends before an atLeast row that moves for its minimum
   * height: the least height in which the row is cut instead
   * (WORD_ROW_FOOTNOTE_START). */
  readonly minimumRowExtentPt?: number;
  readonly nextCursor: TableFragmentCursor | null;
  readonly requiresFreshPage: boolean;
  readonly floatingTablePlacements?: readonly ResolvedFloatingTablePlacementLayout[];
  readonly floatingTableRegistryDelta?: FloatRegistryDeltaPt;
}


/** A cursor as text, without the geometry a cut paragraph holds. */
const cursorPosition = (cursor: Partial<TableFragmentCursor> | null): string => (
  JSON.stringify(cursor, (key, value: unknown) => (key === 'cutParagraph' ? undefined : value)));

/** An optional anchor refinement may replace only a pagination-equivalent result. */
export function acceptTableAnchorReferenceRefinement(
  original: TableFragmentResult,
  adjusted: TableFragmentResult,
): TableFragmentResult {
  if (!original.fragment || original.requiresFreshPage) {
    throw new LayoutInvariantError('INVALID_GEOMETRY', 'An anchor refinement requires an admitted table fragment');
  }
  if (adjusted.fragment && !adjusted.requiresFreshPage
    && adjusted.fragment.advancePt === original.fragment.advancePt
    && JSON.stringify(adjusted.fragment.flowBounds) === JSON.stringify(original.fragment.flowBounds)
    && cursorPosition(adjusted.nextCursor) === cursorPosition(original.nextCursor)) return adjusted;
  // Keep the complete original transaction, including registry lineage. This
  // does not catch acquisition errors or relax any geometry validation.
  return Object.freeze({
    ...original,
    fragment: Object.freeze({
      ...original.fragment,
      diagnostics: Object.freeze([
        ...(original.fragment.diagnostics ?? []),
        Object.freeze({
          code: 'UNSUPPORTED_FEATURE' as const,
          severity: 'warning' as const,
          source: original.fragment.source,
          message: 'A cell-grid anchor refinement was skipped because it changed table flow; its drawing retains the actual-flow paragraph reference',
        }),
      ]),
    }),
  });
}

interface SelectedCell {
  readonly input: TableCellLayoutInput;
  readonly range: readonly BlockContinuationRange[];
  readonly next: TableCellFragmentCursor;
  readonly complete: boolean;
  /** The selection is the source cell's content, whole: taken from the cell's
   * start to its end, each nested table selected as its whole source
   * ({@link TableFragmentResult.wholeSource}). */
  readonly wholeSource: boolean;
  /** A nested table it holds is clipped at its band end because a row's
   * authored track exceeds every band ({@link TableFragmentResult.clipsAuthoredTrack}). */
  readonly clipsAuthoredTrack?: true;
  /** A nested table it holds ends with a row placed whole past the band
   * ({@link TableFragmentResult.wholePastBand}). */
  readonly wholePastBand?: true;
  /** A nested table it holds places an exact row whole and unclipped past
   * its band ({@link TableFragmentResult.exactRowPastBand}). */
  readonly exactRowPastBand?: true;
  /** A nested table it holds paints a cell unit unclipped past its band
   * ({@link TableFragmentResult.cellUnitPastBand}). */
  readonly cellUnitPastBand?: true;
}

interface SelectedRow {
  /** The selection took this cantSplit row, which no band holds, as a row
   * without the property (`word-over-page-cant-split-clip`, mode 15): its
   * first fragment or a continuation of it. Decided where the row is
   * selected; a row that kept the band-end clip does not carry it. */
  readonly splitsCantSplitRow?: true;
  /** The occurrence's own row, whole and unclipped: `input` is that row as
   * acquired, nothing in it or in a table nested in it cut, continued,
   * clipped, recovered or reselected. False for a repeated header occurrence,
   * which is not the table's own row at that position. */
  readonly wholeSource: boolean;
  readonly input: TableRowLayoutInput;
  readonly logicalRowIndex: number;
  readonly fragmentIndex: number;
  readonly ownership: TableFragmentOwnership;
  readonly ranges: readonly (readonly BlockContinuationRange[])[];
  readonly clipAtPageEnd?: boolean;
  /** A cantSplit row no band holds, placed whole and unclipped
   * (TableFragmentContext.overBandCantSplitRow `whole`): the fragment
   * charges no more than its band. */
  readonly wholePastBand?: true;
  /** A row of exact height placed whole past the band, or a row holding
   * one at any depth (WORD_OVER_BAND_EXACT_ROW, `unclipped`): painted
   * unclipped, the fragment charges no more than its band. Unlike
   * {@link wholePastBand} it does not make the row that holds a nested one
   * whole: that row continues with the unit after it. */
  readonly exactPastBand?: true;
  /** A row of exact height placed whole past the band below repeated header
   * rows (WORD_OVER_BAND_EXACT_ROW, `clip-from-row-top`): the fragment is
   * painted to this extent from its top, the header rows and one fresh band
   * of the row. */
  readonly exactClipPt?: number;
  /** A cell unit that no fresh band holds, retained alone, or a row holding
   * one at any depth (WORD_OVER_BAND_CELL_UNIT): painted unclipped, the
   * fragment charges no more than its band, and the row continues on the
   * next page with the unit after it. */
  readonly cellUnitPastBand?: true;
  /** {@link TableFragmentResult.defersFootnote}, with {@link wholePastBand}. */
  readonly defersFootnote?: true;
  /** The row's own box (cell margins, spacing, rules) exceeds a band no fresh
   * page enlarges ({@link partialRow}). Every fragment of the row repeats
   * that box, so what {@link materializeFragment} clips of it takes no
   * further page. */
  readonly clipsOverBandBox?: true;
  /** Clipped because its authored track exceeds every band (partialRow). */
  readonly clipsAuthoredTrack?: true;
  readonly resolvedFloatingTables?: readonly ResolvedFloatingTablePlacementLayout[];
}

const EPSILON_PT = 0.0001;

/** The first block at `cursor` that owns cell flow. A cursor at a block's
 * start skips the blocks that own none (TableCellBlockInput.ownsNoCellFlow:
 * they ride along with whichever fragment takes the content after them), so
 * a decision about what the cell continues with sees that content. */
function nextFlowBlockAt(
  cell: TableCellLayoutInput,
  cursor: TableCellFragmentCursor,
): TableCellBlockInput | undefined {
  let index = cursor.blockIndex;
  if (cursor.paragraphLineStart === 0 && cursor.nestedCursor === null) {
    while (cell.blocks[index]?.ownsNoCellFlow === true) index += 1;
  }
  return cell.blocks[index];
}

function emptyCellCursor(): TableCellFragmentCursor {
  return Object.freeze({
    blockIndex: 0,
    paragraphLineStart: 0,
    nestedCursor: null,
    nestedFragmentIndex: 0,
  });
}

export function startTableFragmentCursor(): TableFragmentCursor {
  return Object.freeze({ rowIndex: 0, rowFragmentIndex: 0, cells: Object.freeze([]) });
}

/**
 * Input position of the acquired row a selected occurrence stands for. Rows
 * keep their source logical index; a projected input (a body or story-root
 * cell-owner segment, possibly led by repeated source headers) does not store
 * logical row i at position i. Index the projected rows once for all of its
 * fragments.
 */
function inputRowIndexOf(source: RetainedTableAcquisition, logicalRowIndex: number): number {
  const { input } = source;
  if (input.rows[logicalRowIndex]?.logicalRowIndex === logicalRowIndex) return logicalRowIndex;
  let indices = inputRowIndices.get(input);
  if (!indices) {
    const byLogicalIndex = new Map<number, number>();
    input.rows.forEach((row, index) => {
      if (!byLogicalIndex.has(row.logicalRowIndex)) byLogicalIndex.set(row.logicalRowIndex, index);
    });
    inputRowIndices.set(input, indices = byLogicalIndex);
  }
  return indices.get(logicalRowIndex) ?? -1;
}

const inputRowIndices = new WeakMap<TableLayoutInput, ReadonlyMap<number, number>>();

function sourceRowFor(
  source: RetainedTableAcquisition,
  logicalRowIndex: number,
): TableRowLayoutInput | undefined {
  return source.input.rows[inputRowIndexOf(source, logicalRowIndex)];
}

type MergeOpener = Readonly<{ cell: TableCellLayoutInput; row: TableRowLayoutInput }>;
const mergeOpenersBySource = new WeakMap<RetainedTableAcquisition, ReadonlyMap<string, MergeOpener>>();

/** A cell's place in the source: its row and grid columns, which every
 * fragment of the row keeps. */
function mergePlaceKey(row: TableRowLayoutInput, cell: TableCellLayoutInput): string {
  return `${row.logicalRowIndex}:${cell.columnStart}:${cell.columnSpan}`;
}

/** For every continuation cell of the source, by its place, the cell that opens its
 * vertical merge and that cell's row: one pass over the rows, carried column by column. */
function mergeOpeners(source: RetainedTableAcquisition): ReadonlyMap<string, MergeOpener> {
  const cached = mergeOpenersBySource.get(source);
  if (cached) return cached;
  const openers = new Map<string, MergeOpener>();
  const open = new Map<string, MergeOpener>();
  source.input.rows.forEach((row, rowIndex) => {
    const above = source.input.rows[rowIndex - 1];
    const next = new Map<string, MergeOpener>();
    for (const cell of row.cells) {
      const key = `${cell.columnStart}:${cell.columnSpan}`;
      if (cell.verticalMerge === 'restart') next.set(key, { cell, row });
      else if (cell.verticalMerge === 'continue'
        && continuesMergeFromAbove(above, row, cell.columnStart, cell.columnSpan)) {
        const opener = open.get(key);
        if (opener) {
          next.set(key, opener);
          openers.set(mergePlaceKey(row, cell), opener);
        }
      }
    }
    open.clear();
    for (const [key, opener] of next) open.set(key, opener);
  });
  mergeOpenersBySource.set(source, openers);
  return openers;
}

function paginationRowHeight(source: RetainedTableAcquisition, rowIndex: number): number {
  const row = source.layout.rows[rowIndex];
  if (!row) return 0;
  // ECMA-376 §17.4.80 requires exact content to remain inside the authored row
  // box. `layoutTable` has already resolved the compatibility-owned exact track,
  // including its bottom-cell-padding addition; content overflow is
  // paint-time clip ink and must not turn a fitting exact row into continuations.
  if (source.input.rows[rowIndex]?.heightRule === 'exact') return Math.max(0, row.heightPt);
  // A vertically merged owner's content requirement and its physical track can
  // land on different source rows. Considering both permits a legal boundary
  // through the span without rewriting restart/continue semantics.
  return Math.max(0, row.heightPt, row.contentHeightPt);
}

// Parent geometry is immutable for an acquisition. Index it once rather than
// flattening every outer row for each nested fragment/capacity trial. Weak
// ownership releases the index with the shaped epoch, including on failure.
const parentCells = new WeakMap<RetainedTableAcquisition, ReadonlyMap<string, TableCellLayout>>();

/**
 * The context a table nested in `parentCell` is fragmented in.
 * `availableHeightPt` is what the cell has left for it here; `freshHeightPt`
 * is the nested table's own fresh band, the most relocating can give it: the
 * cell's whole content band on a fresh page, where the table is the cell
 * fragment's first block. It is not the page's band. Every enclosing inset
 * (cell margins, row rules, cell spacing, repeated header rows) makes the
 * cell's band smaller than the page's, so a nested table measured against
 * the page's band would always appear able to gain space by moving on, and
 * a unit of it that no band can hold (an over-page cantSplit row, a blocked
 * cell unit) would be deferred on every page instead of being handled where
 * it starts its own fresh band.
 *
 * Library reading, not a measurement of nested tables: ECMA-376 §17.4.6
 * speaks of a row that cannot fit on a single page without distinguishing a
 * nested row, whose page is the band its cell can give it; see
 * WORD_OVER_PAGE_CANT_SPLIT_CLIP and LIBRARY_OVER_PAGE_TABLE_CELL_UNIT_CLIP.
 * The remainder estimate of {@link remainingRowAtCursor} keeps the page's
 * band on both sides.
 */
function nestedTableFragmentContext(
  source: RetainedTableAcquisition,
  parentCell: TableCellLayoutInput,
  context: TableFragmentContext,
  availableHeightPt: number,
  freshHeightPt: number,
  nestedBlock?: TableCellBlockInput,
  /** False where the parent row cannot become one whole fragment with a
   * nested cantSplit row (WORD_OVER_PAGE_CANT_SPLIT_CLIP before mode 15:
   * measured for a parent row that starts here and is not exact): the nested
   * row then keeps the band-end clip. */
  parentRowCanBeWhole = true,
): TableFragmentContext {
  let cells = parentCells.get(source);
  if (!cells) {
    const indexed = new Map<string, TableCellLayout>();
    for (const row of source.layout.rows) for (const cell of row.cells) {
      context.chargeSourceScan?.(1);
      // Preserve the original first-match lookup for projected cell owners.
      if (!indexed.has(cell.id)) indexed.set(cell.id, cell);
    }
    cells = indexed;
    parentCells.set(source, cells);
  }
  const retainedCell = cells.get(parentCell.id);
  if (!retainedCell) {
    throw new LayoutInvariantError(
      'INVALID_REFERENCE',
      `nested table fragment lost parent cell geometry: ${parentCell.id}`,
    );
  }
  const bounds = Object.freeze({
    xPt: 0,
    yPt: 0,
    widthPt: retainedCell.contentBounds.widthPt,
    heightPt: Math.max(0, availableHeightPt),
  });
  // The parent's page translation is not this table's: the nested block's own
  // page origin, stated by the parent's page placement, replaces it.
  const {
    pagePlacement: parentPagePlacement, emptyBodyBand: _bodyOnly,
    narrowedBodyBand: _narrowedBodyOnly, wholeRowChargePt: _wholeRowOnly,
    omitsRepeatedHeaders: _pageStartOnly, clipsOverBandTrack: _clippedPageStartOnly,
    repeatedHeaderRowAdmission: _outermostOnly, floatingTallRow: _outermostRowsOnly,
    pageBandBoundPt: _bodyBandsOnly, breakBeforeRowIndex: _bodyRowsOnly, keepNextRows: _bodyTablesOnly,
    // WORD_REPEATED_HEADER_ROW_FIELD_COPY: where it applies, a nested table
    // repeats no header row (WORD_NESTED_TABLE_HEADER_ROWS_ONCE; both rules
    // are off only under __plainTableRowPagination, compat-profile.ts), so
    // its cursors record no first pages, which each of its probe takes would
    // only copy.
    repeatedHeaderRowFields: _outermostFieldsOnly, repeatedHeaderFieldPages: _ownCursorOnly,
    ...inherited
  } = context;
  const origin = nestedBlock ? nestedPageOrigins.get(nestedBlock) : undefined;
  return Object.freeze({
    ...inherited,
    ...(context.clipsNestedOverBandTrack ? { clipsOverBandTrack: true as const } : {}),
    ...(inherited.overBandCantSplitRow === 'whole' && !parentRowCanBeWhole
      ? { overBandCantSplitRow: undefined } : {}),
    // A nested selection that cannot advance tells the row that holds it,
    // which then keeps the clip it had before it was fragmented.
    ...(inherited.overBandCantSplitRow === 'continue'
      ? { reportsNoProgress: true as const } : { nestedBeforeMode15: true as const }),
    ...(inherited.overBandCellUnit === 'unclipped' ? { nestedInUnclippedRow: true as const } : {}),
    availableHeightPt: bounds.heightPt,
    freshPageHeightPt: Math.max(0, freshHeightPt),
    placement: Object.freeze({
      ...context.placement,
      container: Object.freeze({ ...context.placement.container, bounds }),
      cursor: Object.freeze({ xPt: 0, yPt: 0 }),
      availableBounds: bounds,
    }),
    // With its page origin known, the fragment's own positioned children are
    // resolved through it, not through the parent's translation.
    ...(origin && parentPagePlacement ? {
      pagePlacement: Object.freeze({ ...parentPagePlacement, translationPt: origin }),
      finalPlacementTranslationPt: origin,
    } : {}),
  });
}

function paginationRowHeightForOccurrence(
  source: RetainedTableAcquisition,
  row: TableRowLayoutInput,
  rowIndex: number,
  context: TableFragmentContext,
): number {
  if (row === source.input.rows[rowIndex]) return paginationRowHeight(source, rowIndex);
  const occurrenceInput = {
    ...source.input,
    id: `${source.input.id}:row-occurrence:${context.page.occurrenceId}:${row.logicalRowIndex}`,
    rows: [row],
  };
  const occurrence = layoutTable(occurrenceInput, context.placement, context.services).layout;
  // Measured alone, the row carries the table's own top and bottom rules;
  // in the table it carries its own collapsed footprint instead
  // (WORD_COLLAPSED_BORDER_ROW_TRACK_FOOTPRINT).
  const aloneFootprintPt = tableRowBoundaryFootprintsPt(occurrenceInput)[0] ?? 0;
  const inTableFootprintPt = sourceRowFootprintPt(source, rowIndex);
  return Math.max(
    0,
    (occurrence.rows[0]?.heightPt ?? occurrence.advancePt) - aloneFootprintPt + inTableFootprintPt,
  );
}

/** The rule footprint of one row of the table. Only the rows beside it have a
 * say, and a page has its own source (mergedCellPageCut), so no page resolves
 * the rules of the whole table. A merge that goes on in the row above is taken
 * to open there: the rule below that row is the same. */
function sourceRowFootprintPt(source: RetainedTableAcquisition, rowIndex: number): number {
  const { rows } = source.input;
  const above = rows[rowIndex - 1];
  const opened = above && {
    ...above,
    cells: above.cells.map((cell) => (
      cell.verticalMerge === 'continue' ? { ...cell, verticalMerge: 'restart' as const } : cell)),
  };
  return tableRowBoundaryFootprintsPt({
    ...source.input, rows: [...(opened ? [opened] : []), ...rows.slice(rowIndex, rowIndex + 2)],
  })[opened ? 1 : 0] ?? 0;
}

function paginationRowTrackHeightForOccurrence(
  source: RetainedTableAcquisition,
  row: TableRowLayoutInput,
  rowIndex: number,
  context: TableFragmentContext,
): number {
  if (row === source.input.rows[rowIndex]) {
    return Math.max(0, source.layout.rows[rowIndex]?.heightPt ?? 0);
  }
  return paginationRowHeightForOccurrence(source, row, rowIndex, context);
}

/**
 * The last source row that can influence the completed partial row's physical
 * track. Only rows inside the transitive closure of the vertical-merge
 * intervals overlapping the completed row matter: the deficit relocation in
 * table.ts resolveRowHeights reads and grows heights strictly inside each
 * owner's interval, so intervals disjoint from the completed row cannot reach
 * its track. The window is closed transitively because an interval opening
 * inside it may itself reach further down.
 *
 * An interval opens where a cell's role in the window's own grid (`row`
 * first, then the source rows below it) is a restart: the authored one, or
 * the projected empty owner of a cell-owner segment's opening row
 * (`segmentOpeningLogicalRowIndex`, table.ts projectedMergeRole), which every
 * fragment of that row opens. Reading the authored role alone would close the
 * projected owner's interval at the window's end, and its margin deficit
 * would then land on the completed row instead of the interval's last
 * growable track.
 */
export function completedPartialRowWindowEnd(
  row: TableRowLayoutInput,
  sourceRows: readonly TableRowLayoutInput[],
  rowIndex: number,
  segmentOpeningLogicalRowIndex?: TableLayoutInput['segmentOpeningLogicalRowIndex'],
): number {
  let windowEnd = rowIndex;
  for (let scan = rowIndex; scan <= windowEnd && scan < sourceRows.length; scan += 1) {
    const scanned = scan === rowIndex ? row : sourceRows[scan]!;
    const above = scan === rowIndex ? undefined : scan === rowIndex + 1 ? row : sourceRows[scan - 1];
    for (const cell of scanned.cells) {
      // A continuation that opens the window without being a segment's
      // opening row holds no content: its interval is not followed, so the
      // window stays bounded by the authored merges (library policy).
      const opens = cell.verticalMerge === 'restart' || (scanned.logicalRowIndex === segmentOpeningLogicalRowIndex
        && projectedMergeRole(segmentOpeningLogicalRowIndex, above, scanned, cell) === 'restart');
      if (!opens) continue;
      windowEnd = Math.max(
        windowEnd,
        mergeEndRow(sourceRows, scan, cell.columnStart, cell.columnSpan),
      );
    }
  }
  return windowEnd;
}

function completedPartialRowTrackHeight(
  source: RetainedTableAcquisition,
  row: TableRowLayoutInput,
  rowIndex: number,
  context: TableFragmentContext,
): number {
  // A merged owner's deficit is assigned across its complete continuation
  // interval. Resolve that interval once so the completed partial row is
  // charged its physical track, not the owner's full isolated content height.
  // Only the merge window above can influence that track, plus the row right
  // after it, whose top borders and cell spacing resolve the window's bottom
  // boundary. Lay out that bounded window instead of the whole remaining
  // table: with no merge it is two rows, so pagination no longer costs
  // O(remaining rows) per completed partial row.
  const sourceRows = source.input.rows;
  const windowEnd = completedPartialRowWindowEnd(
    row, sourceRows, rowIndex, source.input.segmentOpeningLogicalRowIndex,
  );
  const sliceEnd = Math.min(sourceRows.length, windowEnd + 2);
  const occurrence = layoutTable({
    ...source.input,
    id: `${source.input.id}:completed-partial:${context.page.occurrenceId}:${row.logicalRowIndex}`,
    rows: [row, ...sourceRows.slice(rowIndex + 1, sliceEnd)],
  }, context.placement, context.services).layout;
  return Math.max(0, occurrence.rows[0]?.heightPt ?? 0);
}

function rowRanges(row: TableRowLayoutInput): readonly (readonly BlockContinuationRange[])[] {
  return row.cells.map((cell) => cell.blocks.map((block) => ({
    kind: 'whole' as const,
    blockIndex: block.sourceBlockIndex,
  })));
}

/** WORD_REPEATED_HEADER_ROW_FIELD_COPY: the request field that makes a
 * paragraph of a repeated header row, or of a table nested in one, show the
 * fields of the header row's first occurrence. */
function repeatedHeaderFieldPage(
  ownership: TableFragmentOwnership,
  context: TableFragmentContext,
  row: Pick<TableRowLayoutInput, 'logicalRowIndex'>,
): Pick<PageDependentTableBlockRequest, 'fieldPageIndex'> | undefined {
  if (context.copiedHeaderFieldPageIndex !== undefined) {
    return { fieldPageIndex: context.copiedHeaderFieldPageIndex };
  }
  const pages = ownership === 'repeated-header' ? context.repeatedHeaderFieldPages : undefined;
  const fieldPageIndex = pages ? headerRowFirstPage(pages, row.logicalRowIndex) : undefined;
  return fieldPageIndex === undefined || fieldPageIndex === context.page.physicalPageIndex
    ? undefined : { fieldPageIndex };
}

/** Whether a table holds, at any depth, a paragraph re-acquired per page
 * (TableCellBlockInput.pageDependent), read once per acquisition. */
const pageDependentTables = new WeakMap<RetainedTableAcquisition, boolean>();
function holdsPageDependentBlock(source: RetainedTableAcquisition): boolean {
  let known = pageDependentTables.get(source);
  if (known === undefined) {
    known = source.input.rows.some((row) => row.cells.some((cell) => cell.blocks.some((block) => {
      if (block.pageDependent === true) return true;
      const nested = block.layout.kind === 'table' ? source.nestedById[block.layout.id] : undefined;
      return nested !== undefined && holdsPageDependentBlock(nested);
    })));
    pageDependentTables.set(source, known);
  }
  return known;
}

function pageDependentBlockRequest(
  row: TableRowLayoutInput,
  cell: TableCellLayoutInput,
  block: TableCellBlockInput,
  ownership: TableFragmentOwnership,
  context: TableFragmentContext,
): PageDependentTableBlockRequest {
  return {
    logicalRowIndex: row.logicalRowIndex,
    logicalCellIndex: row.cells.indexOf(cell),
    sourceBlockIndex: block.sourceBlockIndex,
    ownership,
    page: context.page,
    ...repeatedHeaderFieldPage(ownership, context, row),
    acquired: block.layout,
    ...(cell.verticalText ? { verticalCellMode: cell.verticalText.mode } : {}),
    ...(cell.verticalText && row.heightRule === 'exact' ? { verticalCellExactRow: true as const } : {}),
    ...(cell.anchorCellContentHeightPt !== undefined ? { anchorCellContentHeightPt: cell.anchorCellContentHeightPt } : {}),
    ...(cell.splitRowFragment ? { splitRowFragment: true as const } : {}),
  };
}

function rowForOccurrence(
  source: RetainedTableAcquisition,
  row: TableRowLayoutInput,
  ownership: TableFragmentOwnership,
  context: TableFragmentContext,
): TableRowLayoutInput {
  const reacquire = context.reacquirePageDependentBlock;
  // WORD_REPEATED_HEADER_ROW_FIELD_COPY: a table nested in a row whose
  // fields show another page is laid out again with that page's fields. Its
  // acquisition holds the fields of the page being laid out.
  const copiedFieldPage = repeatedHeaderFieldPage(ownership, context, row)?.fieldPageIndex;
  const copiedNested = (block: TableCellBlockInput): RetainedTableAcquisition | undefined => {
    if (copiedFieldPage === undefined || block.layout.kind !== 'table') return undefined;
    const nested = source.nestedById[block.layout.id];
    return nested && holdsPageDependentBlock(nested) ? nested : undefined;
  };
  if (!reacquire || !row.cells.some((cell) => (
    cell.blocks.some((block) => block.pageDependent === true || copiedNested(block) !== undefined)
  ))) return row;
  return {
    ...row,
    cells: row.cells.map((cell) => ({
      ...cell,
      blocks: cell.blocks.map((block) => {
        const nested = copiedNested(block);
        if (nested) {
          return {
            ...block,
            layout: layoutNestedWhole(nested, nestedWholeContext(
              context, nested, nestedCellContentWidthPt(source, cell, context), undefined, copiedFieldPage,
            )),
          };
        }
        return block.pageDependent === true
        ? {
            ...block,
            layout: reacquire(pageDependentBlockRequest(row, cell, block, ownership, context)),
          }
        : block;
      }),
    })),
  };
}

/** The content width of a retained table cell, which a table nested in it
 * is laid out in. */
function nestedCellContentWidthPt(
  source: RetainedTableAcquisition,
  cell: TableCellLayoutInput,
  context: TableFragmentContext,
): number {
  const retainedCell = floatingTableIndexOf(source).cellById.get(cell.id);
  if (!retainedCell) {
    throw new LayoutInvariantError('INVALID_REFERENCE', `nested table lost parent cell geometry: ${cell.id}`);
  }
  context.chargeSourceScan?.(1);
  return retainedCell.contentBounds.widthPt;
}

type PagePoint = Readonly<{ xPt: number; yPt: number }>;

/**
 * Page position of a nested table block's local origin in the occurrence that
 * holds it, stated by that occurrence's page placement. A fragment of the
 * nested table taken there places its own page-placed content through it, at
 * every nesting depth. Keyed by the immutable placed block input.
 */
const nestedPageOrigins = new WeakMap<TableCellBlockInput, PagePoint>();

/**
 * A retained table's §17.4.57 positioned children by host cell (indices into
 * `floatingTables`, in source order), and its acquired cells by id. Both are
 * fixed by the immutable acquisition, so each table is indexed once (its page sources share the index), and a
 * row finds its own children in time proportional to its cells and children
 * rather than to every child of the table. Keyed by the acquisition, released
 * with it.
 */
type FloatingTableIndex = Readonly<{
  byHostCell: ReadonlyMap<string, readonly number[]>;
  cellById: ReadonlyMap<string, TableLayout['rows'][number]['cells'][number]>;
}>;

const floatingTableIndexes = new WeakMap<RetainedTableAcquisition, FloatingTableIndex>();

function floatingTableIndexOf(source: RetainedTableAcquisition): FloatingTableIndex {
  const known = floatingTableIndexes.get(source);
  if (known) return known;
  const byHostCell = new Map<string, number[]>();
  source.floatingTables.forEach((occurrence, index) => {
    const hosted = byHostCell.get(occurrence.hostCellId);
    if (hosted) hosted.push(index);
    else byHostCell.set(occurrence.hostCellId, [index]);
  });
  const cellById = new Map<string, TableLayout['rows'][number]['cells'][number]>();
  for (const row of source.layout.rows) {
    for (const cell of row.cells) if (!cellById.has(cell.id)) cellById.set(cell.id, cell);
  }
  const index: FloatingTableIndex = Object.freeze({ byHostCell, cellById });
  floatingTableIndexes.set(source, index);
  return index;
}

/**
 * Placement probes of one fragment's growing list of selected rows. A probe
 * of a candidate is the row the fragment lays out after those rows — the
 * last row of the table laid out from them and the candidate — taken from the
 * table's exact prefix tracks (table.ts tablePrefixTracks). Those resolve the
 * rows before the list's last one once each and resolve a probe in time
 * bounded by the row's own cells and the merges crossing it, so one list's
 * probes cost work proportional to its rows whatever the merges: under merges
 * continuing through every row, for `exact` rows (whose merge deficit lands
 * above them) and for full-row probes (cell heights, vAlign offsets, merge
 * growth on the candidate) alike. Released with the list. A table laid out
 * whole is not probed: it is placed against its own final layout
 * ({@link layoutNestedWholeAt}).
 */
type FragmentRowTracks = TablePrefixTracks;

function startFragmentRowTracks(source: RetainedTableAcquisition, context: TableFragmentContext): FragmentRowTracks {
  return tablePrefixTracks(source.input, context.services);
}

/** The candidate as the last row of the whole prefix: the probe of a grid the
 * prefix tracks do not resolve (two owners claiming one column of a row).
 *
 * Reachability: canonical DOCX acquisition does not produce such a grid. It
 * assigns each row's cells sequential grid columns from the row's gridBefore,
 * each span at least one column and clamped to the grid
 * (table-acquisition.ts, table-source-acquisition.ts), so the cells of one
 * row claim disjoint columns; and a merge stays open into a row only through
 * a continuation cell of that row with the owner's own start and span
 * (table.ts resolveRowTrack, continuesMerge; ECMA-376 §17.4.84 merges cells
 * of the same grid columns), so every open owner's columns are those of one
 * of the row's own cells. The public document model carries no column start
 * to break this. Only a TableLayoutInput built by hand outside acquisition
 * reaches here.
 *
 * Cost: laying out the prefix is proportional to it, so a fragment probing
 * such a grid row by row costs the square of its rows. Each probe is charged
 * to the session's acquisition budget (runtime-state.ts), as a speculative
 * whole layout nested in another is: the fallback is bounded in count, not
 * made linear in the input, and needs no budget of its own since canonical
 * input never takes it. */
function wholePrefixProbe(
  source: RetainedTableAcquisition,
  preceding: readonly TableRowLayoutInput[],
  candidate: TableRowLayoutInput,
  context: TableFragmentContext,
): TableRowLayout {
  paragraphAcquisitionCacheOf(context.services)?.noteMiss();
  const laidOut = layoutTable({
    ...source.input,
    id: `${source.input.id}:page-origin-probe:${context.page.occurrenceId}:${candidate.logicalRowIndex}`,
    rows: [...preceding, candidate],
  }, context.placement, context.services).layout;
  const row = laidOut.rows[laidOut.rows.length - 1];
  if (!row) throw new Error('Page origin probe lost its row');
  return row;
}

/** The candidate laid out after `preceding` as the fragment will lay it out,
 * in fragment coordinates. */
function probeFragmentRow(
  source: RetainedTableAcquisition,
  preceding: readonly TableRowLayoutInput[],
  candidate: TableRowLayoutInput,
  context: TableFragmentContext,
  tracks: FragmentRowTracks,
): TableRowLayout {
  return tracks.row(preceding, candidate, context.placement)
    ?? wholePrefixProbe(source, preceding, candidate, context);
}

/**
 * The placement a nested table is acquired with (table-acquisition.ts) in a
 * cell content box `widthPt` wide, and the page placement of the content
 * below its own cells through `origin`, the page position of its local
 * origin.
 */
function nestedWholeContext(
  context: TableFragmentContext,
  nested: RetainedTableAcquisition,
  widthPt: number,
  /** Absent: laid out without page placement, as acquired. */
  origin: PagePoint | undefined,
  /** WORD_REPEATED_HEADER_ROW_FIELD_COPY: the table is nested in a row whose
   * fields show this page (TableFragmentContext.copiedHeaderFieldPageIndex). */
  copiedHeaderFieldPageIndex?: number,
): TableFragmentContext {
  const bounds = Object.freeze({ xPt: 0, yPt: 0, widthPt, heightPt: 1 });
  const { pagePlacement, ...unplaced } = context;
  return Object.freeze({
    ...(origin ? context : unplaced),
    repeatedHeaderFieldPages: undefined,
    copiedHeaderFieldPageIndex,
    paragraphAnchorReferenceDeltaPt: undefined,
    emptyBodyBand: undefined,
    narrowedBodyBand: undefined,
    wholeRowChargePt: undefined,
    omitsRepeatedHeaders: undefined,
    clipsOverBandTrack: undefined,
    clipsNestedOverBandTrack: undefined,
    pageBandBoundPt: undefined,
    placement: Object.freeze({
      container: Object.freeze({ id: nested.input.flowDomainId, kind: 'tableCell' as const, bounds }),
      cursor: Object.freeze({ xPt: 0, yPt: 0 }),
      availableBounds: bounds,
    }),
    ...(origin ? { pagePlacement: Object.freeze({ ...pagePlacement!, translationPt: origin }) } : {}),
  });
}

/** Whether a table laid out whole has anything only a page position places:
 * §17.4.57 positioned tables at any depth, or text boxes holding them. */
export function hasPagePlacedTableContent(source: RetainedTableAcquisition): boolean {
  return hasPagePlacedContent(source);
}

/** A story table laid out whole at a known page translation (the context's
 * `pagePlacement.translationPt`), as {@link layoutNestedWhole} lays out a
 * nested one: positioned children given final frames, page-placed content
 * below its cells placed through it. */
export function layoutWholeTableOnPage(
  source: RetainedTableAcquisition,
  context: TableFragmentContext,
): TableLayout {
  return layoutNestedWhole(source, context);
}

/**
 * A nested table laid out whole at the page origin its context's placement
 * states (an in-flow nested table in a whole row, a positioned table at its
 * final frame): the content below its cells is placed through it
 * ({@link rowPagePlacement}) and its own §17.4.57 positioned children are
 * given their final frames there, row by row in source order, by the same
 * {@link finalFrameRow} step a fragment holding the whole table takes, so
 * their anchor paragraphs wrap and their own content is placed through them
 * in turn. Both read each row where the whole table's own layout puts it
 * ({@link layoutNestedWholeAt}). The resolutions are this layout's own page
 * placements; like any final frame they avoid the floats of the context's
 * registry snapshot, and they are not committed to the page registry, which
 * only a paginated table's direct children enter.
 */
function layoutNestedWhole(
  nested: RetainedTableAcquisition,
  context: TableFragmentContext,
): TableLayout {
  // Each pass of a solve in such a layout that moves an origin repeats every
  // layout nested in it, so nesting multiplies the per-loop guards (a pass
  // revisiting an origin reuses its layout: rowPagePlacement,
  // resolveFinalFrameChild). A layout inside another one is therefore
  // charged to the session's acquisition budget (runtime-state.ts), which
  // bounds the total; the outermost one is bounded by its caller's own
  // loops, per row and pass.
  if (nestedWholeDepth > 0) {
    paragraphAcquisitionCacheOf(context.services)?.noteMiss();
  }
  nestedWholeDepth += 1;
  try {
    return layoutNestedWholeAt(nested, context);
  } finally {
    nestedWholeDepth -= 1;
  }
}

/** Depth of {@link layoutNestedWhole} calls in progress (layout is synchronous). */
let nestedWholeDepth = 0;

/**
 * The whole table's rows placed where its own final layout puts them (library
 * policy). A row of a table laid out whole is not the last row of the rows
 * above it: a merge continuing below it gives its deficit to a later row (or,
 * through `exact` rows, to an earlier one; table.ts resolveRowTrack), so its
 * track — and with it every centered or bottom vAlign offset and every later
 * row's top — is the whole table's, not its prefix's. Each row's page-placed
 * content (nested tables through their page origin, text-box paragraphs
 * through their page translation; {@link rowPagePlacement}) and the track a
 * row hosting positioned children resolves them in (its top, height and
 * owned merges' extent, so its anchors and vAlign offsets; finalFrameRow,
 * table.ts laidOutTableTracks) are therefore read from the table laid out
 * from every row. That content can change the rows it is placed in (an
 * anchor paragraph wrapping below a child, a nested table growing), and so
 * the layout it is read from, so the pair is solved to an exact fixed point:
 * a pass reads the placements and tracks from the previous pass's layout
 * (the first from the acquired rows), prepares every row from them in source
 * order — each positioned child resolved once per pass, against the registry
 * of the children before it, starting from its previous pass's resolution —
 * and lays the prepared rows out; the layout whose placements and tracks are
 * the ones its rows were prepared with is accepted. No threshold is applied;
 * a cycle or exhaustion fails closed, like the per-row loops.
 *
 * Cost: a pass lays the table out once, builds its tracks once when a row
 * hosts a child, and reads each row once, so a pass is proportional to the
 * table, and the passes are bounded by the resource guard. A pass that keeps
 * a row's placement reuses its placed row, and one that also keeps its track
 * and the registry before it reuses its prepared row, so only rows whose
 * geometry moved are prepared again; nested layouts placed through an origin
 * a pass revisits are reused across passes. The confirming pass prepares and
 * lays out nothing.
 */
function layoutNestedWholeAt(
  nested: RetainedTableAcquisition,
  context: TableFragmentContext,
): TableLayout {
  // WORD_REPEATED_HEADER_ROW_FIELD_COPY: in a repeated header row, every row
  // shows the fields of the header row's first occurrence.
  const sourceRows = context.copiedHeaderFieldPageIndex === undefined
    ? nested.input.rows
    : nested.input.rows.map((row) => rowForOccurrence(nested, row, 'source', context));
  const copiedFieldPage = context.copiedHeaderFieldPageIndex;
  const layoutRows = (rows: readonly TableRowLayoutInput[]) => layoutTableFragment(
    nested, { ...nested.input, rows }, context.placement, context.services,
    copiedFieldPage === undefined ? undefined : () => copiedFieldPage,
  ).layout;
  const placedWhole: PlacedWholeLayouts = new Map();
  const placements: readonly (RowPagePlacement | null)[] = needsNestedPageOrigins(nested, context.chargeSourceScan)
    ? sourceRows.map((row) => rowPagePlacement(nested, row, 'source', context, placedWhole))
    : [];
  const origin = context.pagePlacement?.translationPt;
  const resolvesChildren = nested.floatingTables.length > 0 && origin !== undefined
    && context.floatingTableFrames !== undefined && context.reacquirePageDependentBlock !== undefined;
  if (!resolvesChildren && !placements.some((placement) => placement !== null)) {
    return layoutRows(sourceRows);
  }
  const wholeContext: TableFragmentContext = resolvesChildren && origin
    ? Object.freeze({ ...context, finalPlacementTranslationPt: origin })
    : context;
  const initialRegistry: readonly FloatRegistryEntryPt[] = context.floatingTableRegistry?.entries ?? [];
  const initialParagraphId = context.floatingTableRegistry?.nextParagraphId ?? 0;
  // Only a row hosting a positioned child reads its track (finalFrameRow).
  const { byHostCell } = floatingTableIndexOf(nested);
  const hostsChild = sourceRows.map((row) => (
    resolvesChildren && row.cells.some((cell) => byHostCell.has(cell.id))
  ));
  type PreparedRow = Readonly<{
    placementKey: string;
    placed: TableRowLayoutInput;
    trackKey: string | null;
    registry: readonly FloatRegistryEntryPt[];
    nextParagraphId: number;
    prepared: ReturnType<typeof finalFrameRow>;
  }>;
  type Pass = Readonly<{
    state: string;
    rows: readonly TableRowLayoutInput[];
    prepared: readonly PreparedRow[];
    resolved: readonly ResolvedFloatingTablePlacementLayout[];
    layout: TableLayout;
  }>;
  const step = (previous: Pass | null): Pass => {
    const laidOut = previous?.layout ?? layoutRows(sourceRows);
    const laidOutRows = previous?.rows ?? sourceRows;
    const laidOutRow = (rowIndex: number): TableRowLayout => {
      const row = laidOut.rows[rowIndex];
      if (!row) throw new LayoutInvariantError('INVALID_REFERENCE', `whole table lost row ${rowIndex}`);
      return row;
    };
    const placementStates = sourceRows.map((_row, rowIndex) => (
      placements[rowIndex]?.stateAt(laidOutRows[rowIndex]!, laidOutRow(rowIndex)) ?? null
    ));
    // A hosting row's track in this layout: its top, its height and, for a
    // merge it owns, the merge's last row are the whole table's, so its
    // children's anchors and its cells' vAlign offsets are the ones this
    // layout paints (table.ts laidOutTableTracks), not those of the row laid
    // out by itself, where a merge it starts would end in it.
    const trackKeys = sourceRows.map((_row, rowIndex) => (
      hostsChild[rowIndex] ? rowTrackKey(laidOutRow(rowIndex)) : null
    ));
    const state = JSON.stringify([placementStates, trackKeys]);
    // The rows were prepared with this layout's own placements and tracks.
    if (previous?.state === state) return previous;
    let tracks: ReturnType<typeof laidOutTableTracks> | null = null;
    const trackOf = (rowIndex: number): RowTrack => (candidate) => {
      const built = tracks ?? laidOutTableTracks({ ...nested.input, rows: laidOutRows }, laidOut, context.placement);
      tracks = built;
      return { input: candidate, row: built.row(rowIndex, candidate) };
    };
    let registry = initialRegistry;
    let nextParagraphId = initialParagraphId;
    const rows: TableRowLayoutInput[] = [];
    const preparedRows: PreparedRow[] = [];
    const resolved: ResolvedFloatingTablePlacementLayout[] = [];
    sourceRows.forEach((sourceRow, rowIndex) => {
      const placementState = placementStates[rowIndex] ?? null;
      const placementKey = JSON.stringify(placementState);
      const trackKey = trackKeys[rowIndex] ?? null;
      const known = previous?.prepared[rowIndex];
      const placed = placementState === null
        ? sourceRow
        : known?.placementKey === placementKey
          ? known.placed
          : placements[rowIndex]!.rowFor(placementState);
      // A row whose track moved starts from its previous pass's children
      // (finalFrameRow seed).
      const prepared = trackKey === null
        ? { row: placed, resolved: [], registry, nextParagraphId }
        : known && known.placed === placed && known.trackKey === trackKey
          && known.registry === registry && known.nextParagraphId === nextParagraphId
          ? known.prepared
          : finalFrameRow(
            nested, placed, 'source', trackOf(rowIndex), wholeContext, registry, nextParagraphId,
            startTableFragmentCursor(), () => true, known?.prepared.resolved,
          );
      preparedRows.push({ placementKey, placed, trackKey, registry, nextParagraphId, prepared });
      rows.push(prepared.row);
      resolved.push(...prepared.resolved);
      registry = prepared.registry;
      nextParagraphId = prepared.nextParagraphId;
    });
    return Object.freeze({
      state,
      rows: Object.freeze(rows),
      prepared: Object.freeze(preparedRows),
      resolved: Object.freeze(resolved),
      layout: layoutRows(rows),
    });
  };
  let solved: Pass;
  try {
    solved = convergeExactState<Pass>({
      step,
      stateOf: (pass) => pass.state,
      // Resource guard only; exact equality determines acceptance.
      limit: scaleInternalLimit(TABLE_CONVERGENCE_PASS_LIMIT, layoutLimitScaleOf(context.services)),
    }).value;
  } catch (error) {
    if (error instanceof ExactConvergenceError) {
      throw new LayoutInvariantError(
        'NON_CONVERGENCE',
        `whole table page placement did not converge (${error.reason}; ${error.states.length} states)`,
      );
    }
    throw error;
  }
  const { layout, resolved } = solved;
  return resolved.length === 0 ? layout : Object.freeze({
    ...layout,
    resolvedFloatingTables: resolved,
    ...(context.floatingTableRegistry ? {
      resolvedFloatingTableCoordinateSpace: context.floatingTableRegistry.coordinateSpace,
    } : {}),
  });
}

/** The page position of the content below one cell of a row. */
type CellPagePlacement = Readonly<{
  nested: readonly Readonly<{ blockIndex: number; origin: PagePoint; widthPt: number }>[];
  /** Paragraphs whose text boxes hold page-placed content: their page
   * translation. */
  hostFlows: readonly Readonly<{ blockIndex: number; translation: PagePoint & Readonly<{ cellContentTopPt: number }> }>[];
  /** The laid-out occurrence is a fragment of the row split across pages
   * (TableCellLayoutInput.splitRowFragment). */
  splitRow?: true;
}>;

const UNPLACED_CELL: CellPagePlacement = Object.freeze({ nested: [], hostFlows: [] });

/** Nested tables laid out whole through a page origin, by table, origin and
 * width: one placement's (every pass of its solve reuses an origin it
 * revisits), released with it. */
type PlacedWholeLayouts = Map<string, TableLayout>;

/**
 * Page placement of the content below a row's cells (library policy): a
 * nested table block holding page-placed content (§17.4.57 positioned tables
 * at any depth below it) and a cell paragraph whose text boxes hold such
 * content are given their page position. `stateAt` reads that position from
 * a laid-out occurrence of the row; `rowFor` places the content there. A
 * nested table laid out whole here is laid out whole through its origin
 * ({@link layoutNestedWhole}); a fragment of it is taken through the origin.
 * A paragraph is re-acquired with its page translation, so its text boxes'
 * stories are given their page frames. Without a page placement (a step that
 * owns no page) the content keeps its acquisition (null), as a table's direct
 * positioned children do without frames.
 */
type RowPagePlacement = Readonly<{
  /** The placement where `laidOutRow`, the occurrence `laidOutInput` laid
   * out (for a continued row, its remainder), puts the row's content.
   * `splitRow`: that occurrence is a fragment of the row split across pages. */
  stateAt: (laidOutInput: TableRowLayoutInput, laidOutRow: TableRowLayout, splitRow?: boolean) => readonly CellPagePlacement[];
  rowFor: (state: readonly CellPagePlacement[]) => TableRowLayoutInput;
}>;

function rowPagePlacement(
  source: RetainedTableAcquisition,
  row: TableRowLayoutInput,
  ownership: TableFragmentOwnership,
  context: TableFragmentContext,
  placedWholeLayouts: PlacedWholeLayouts,
  cursor?: TableFragmentCursor,
): RowPagePlacement | null {
  const keepsInsertionReference = (cellIndex: number, blockIndex: number): boolean => (
    context.paragraphAnchorReferenceDeltaPt !== undefined
    && ownership === 'source'
    && (!cursor || (cursor.rowIndex === 0 && cursor.rowFragmentIndex === 0 && cursor.cells.length === 0))
    && row.logicalRowIndex === 0 && !row.repeatedHeader
    && cellIndex === 0 && blockIndex === 0
    && wordGridFramePreservesEmptyCarrierReference(row.cells[cellIndex]!)
  );
  if (!rowNeedsPageOrigins(source, row, context.chargeSourceScan) && !keepsInsertionReference(0, 0)) return null;
  const owner = context.pagePlacement;
  if (!owner) return null;
  const translation = owner.translationPt;
  // Blocks before a continued row's cell cursor were placed by earlier
  // fragments.
  const continuing = cursor !== undefined && cursor.rowFragmentIndex > 0;
  const firstBlock = (cellIndex: number) => (
    continuing ? cursor.cells[cellIndex]?.blockIndex ?? 0 : 0
  );
  const stateAt = (
    candidate: TableRowLayoutInput,
    laidOutRow: TableRowLayout,
    splitRow = false,
  ): readonly CellPagePlacement[] => (
    candidate.cells.map((cell, cellIndex): CellPagePlacement => {
      const laidOutCell = laidOutRow.cells[cellIndex];
      const start = firstBlock(cellIndex);
      if (!laidOutCell || !cell.blocks.slice(start).some((block) => (
        blockNeedsPageOrigin(source, block, context.chargeSourceScan) || keepsInsertionReference(cellIndex, start)
      ))) return UNPLACED_CELL;
      const placedAt = (blockIndex: number) => laidOutCell.blocks[blockIndex - start];
      const cellTopPt = translation.yPt + laidOutCell.flowBounds.yPt;
      const contentXPt = translation.xPt + laidOutCell.contentBounds.xPt;
      const nested: { blockIndex: number; origin: PagePoint; widthPt: number }[] = [];
      const hostFlows: { blockIndex: number; translation: PagePoint & { cellContentTopPt: number } }[] = [];
      for (let blockIndex = start; blockIndex < cell.blocks.length; blockIndex += 1) {
        const block = cell.blocks[blockIndex]!;
        const placed = placedAt(blockIndex);
        if (!placed || (!blockNeedsPageOrigin(source, block, context.chargeSourceScan)
          && !keepsInsertionReference(cellIndex, blockIndex))) continue;
        const placedTopPt = cellTopPt + placed.offsetPt;
        if (block.layout.kind === 'table') {
          // A nested table's local origin is placed at its cell content x and
          // block offset (table.ts placedChildInkBounds).
          nested.push({
            blockIndex,
            origin: { xPt: contentXPt, yPt: placedTopPt },
            widthPt: laidOutCell.contentBounds.widthPt,
          });
        } else if (block.layout.kind === 'paragraph') {
          // Page point → this paragraph's acquired coordinates (the inverse
          // of table.ts child placement): the translation its host flow, and
          // so its text boxes' stories, receive on the page. An overlay
          // placed from the cell content top (page-layers.ts, cellTopVertical)
          // receives that top's translation instead.
          hostFlows.push({
            blockIndex,
            translation: {
              xPt: contentXPt - block.layout.flowBounds.xPt,
              yPt: placedTopPt - block.layout.flowBounds.yPt,
              cellContentTopPt: translation.yPt + laidOutCell.contentBounds.yPt - (laidOutCell.blockShiftPt ?? 0),
            },
          });
        }
      }
      return { nested, hostFlows, ...(splitRow ? { splitRow: true as const } : {}) };
    })
  );
  const placedWhole = (
    block: TableCellBlockInput,
    at: Readonly<{ origin: PagePoint; widthPt: number }>,
  ): TableLayout => {
    const key = JSON.stringify([block.layout.id, at.origin, at.widthPt]);
    const known = placedWholeLayouts.get(key);
    if (known) return known;
    const nested = source.nestedById[block.layout.id]!;
    const layout = layoutNestedWhole(
      nested,
      nestedWholeContext(
        context, nested, at.widthPt, at.origin, repeatedHeaderFieldPage(ownership, context, row)?.fieldPageIndex,
      ),
    );
    placedWholeLayouts.set(key, layout);
    return layout;
  };
  const rowFor = (state: readonly CellPagePlacement[]): TableRowLayoutInput => ({
    ...row,
    cells: row.cells.map((cell, logicalCellIndex) => {
      const cellState = state[logicalCellIndex];
      if (!cellState || cellState === UNPLACED_CELL) return cell;
      return {
        ...cell,
        blocks: cell.blocks.map((block, blockIndex): TableCellBlockInput => {
          const nestedAt = cellState.nested.find((candidate) => candidate.blockIndex === blockIndex);
          if (nestedAt) {
            // A nested table this fragment continues keeps its acquisition;
            // its remainder is taken through the origin.
            const continues = continuing
              && blockIndex === firstBlock(logicalCellIndex)
              && cursor.cells[logicalCellIndex]?.nestedCursor != null;
            const placed: TableCellBlockInput = continues
              ? { ...block }
              : { ...block, layout: placedWhole(block, nestedAt) };
            nestedPageOrigins.set(placed, nestedAt.origin);
            return placed;
          }
          const hostFlow = cellState.hostFlows
            .find((candidate) => candidate.blockIndex === blockIndex)?.translation;
          if (!hostFlow) return block;
          return {
            ...block,
            layout: owner.reacquireParagraph({
              logicalRowIndex: row.logicalRowIndex,
              logicalCellIndex,
              sourceBlockIndex: block.sourceBlockIndex,
              ownership,
              page: context.page,
              ...repeatedHeaderFieldPage(ownership, context, row),
              acquired: block.layout,
              ...(cell.verticalText ? { verticalCellMode: cell.verticalText.mode } : {}),
              ...(cell.verticalText && row.heightRule === 'exact' ? { verticalCellExactRow: true as const } : {}),
              ...(cell.anchorCellContentHeightPt !== undefined ? { anchorCellContentHeightPt: cell.anchorCellContentHeightPt } : {}),
              // The logical row is re-acquired for the fragment that lays it
              // out, so the overlay and its story take one placement.
              ...(cell.splitRowFragment || cellState.splitRow ? { splitRowFragment: true as const } : {}),
              hostFlowPageTranslationPt: hostFlow,
              ...(keepsInsertionReference(logicalCellIndex, blockIndex) ? {
                paragraphAnchorReferenceDeltaPt: context.paragraphAnchorReferenceDeltaPt,
              } : {}),
            }),
          };
        }),
      };
    }),
  });
  return Object.freeze({ stateAt, rowFor });
}

/**
 * {@link rowPagePlacement} of a row of a paginated fragment. The row (or, for
 * a continued row, the remainder this fragment lays out; for a row this
 * fragment cuts, the cut occurrence) is probed after the rows already
 * selected in this fragment, as the fragment lays them out
 * ({@link probeFragmentRow}), or, once the fragment has been materialized,
 * in that materialization's own track of the row (`frame.final`; see
 * {@link takeTableFragment}). Everything is repeated until exact (re-acquired
 * content can move the blocks after it). `frame.seed`, the row this placed in
 * a previous pass, only starts the iteration; `frame.used` is told the track
 * the accepted placement was read from.
 */
function placeRowNestedContent(
  source: RetainedTableAcquisition,
  row: TableRowLayoutInput,
  precedingRows: () => readonly TableRowLayoutInput[],
  ownership: TableFragmentOwnership,
  context: TableFragmentContext,
  tracks: FragmentRowTracks,
  cursor?: TableFragmentCursor,
  cutOf?: (candidate: TableRowLayoutInput) => TableRowLayoutInput | null,
  frame?: FragmentRowFrame,
): TableRowLayoutInput {
  const placement = rowPagePlacement(source, row, ownership, context, new Map(), cursor);
  if (!placement) return row;
  const preceding = precedingRows();
  // A continued row is probed as the remainder this fragment lays out.
  const continuing = cursor !== undefined && cursor.rowFragmentIndex > 0;
  const stateOf = (candidate: TableRowLayoutInput): readonly CellPagePlacement[] => {
    // A row this fragment cuts is probed as the cut occurrence: its track and
    // so every non-top vAlign offset are the cut's, not the uncut row's.
    const probed = cutOf?.(candidate) ?? (continuing
      ? remainingRowAtCursor(source, candidate, cursor, context, new Map())
      : candidate);
    const laidOut = frame?.final
      ? frame.final(probed)
      : probeFragmentRow(source, preceding, probed, context, tracks);
    frame?.used(laidOut);
    return placement.stateAt(
      candidate, laidOut, continuing || probed.cells.some((cell) => cell.splitRowFragment === true),
    );
  };
  try {
    return convergeExactState<Readonly<{ row: TableRowLayoutInput; state: string }>>({
      seedState: JSON.stringify(null),
      step: (previous) => {
        const state = stateOf(previous?.row ?? frame?.seed ?? row);
        return Object.freeze({ row: placement.rowFor(state), state: JSON.stringify(state) });
      },
      stateOf: (pass) => pass.state,
      // Resource guard only; exact equality determines acceptance.
      limit: scaleInternalLimit(TABLE_CONVERGENCE_PASS_LIMIT, layoutLimitScaleOf(context.services)),
    }).value.row;
  } catch (error) {
    if (error instanceof ExactConvergenceError) {
      throw new LayoutInvariantError(
        'NON_CONVERGENCE',
        `page placement below a table row did not converge (${error.reason}; ${error.states.length} states)`,
      );
    }
    throw error;
  }
}

/**
 * A §17.4.57 positioned child with page-placed content of its own (library
 * policy). The positioned nested table is placed by the final frame resolved
 * here, so the page position of its local origin is that frame's: the
 * content below its cells (its own positioned children, at any in-flow depth
 * below it) is placed through it, exactly as a paginated table places it
 * through its page translation. The frame depends on the placed child's
 * extent (the vertical page clamp, the registry avoidance) and the placement
 * on the frame, so the pair is iterated to an exact fixed point: the frame
 * the placed child resolves to is the frame it was placed through. No
 * threshold is applied; a cycle or exhaustion fails closed like the
 * final-frame reflow around it. Without a page placement the child keeps its
 * acquisition.
 */
function resolveFinalFrameChild<R extends Readonly<{ placement: ResolvedFloatingTablePlacementLayout }>>(
  source: RetainedTableAcquisition,
  occurrence: RetainedTableAcquisition['floatingTables'][number],
  context: TableFragmentContext,
  resolveWith: (child: TableLayout) => R,
): R {
  // The placement being resolved already found this child.
  const nested = source.nestedById[occurrence.tableId]!;
  if (!hasPagePlacedContent(nested, context.chargeSourceScan) || !context.pagePlacement) return resolveWith(nested.layout);
  const hostCell = floatingTableIndexOf(source).cellById.get(occurrence.hostCellId);
  if (!hostCell) throw new LayoutInvariantError('INVALID_REFERENCE', `${occurrence.hostCellId} is not a cell`);
  // The child is acquired in its host cell's content box (table-acquisition.ts).
  const widthPt = hostCell.contentBounds.widthPt;
  // The child placed through each origin this solve visits, laid out once: a
  // pass that confirms the previous origin (the fixed point) is the previous
  // pass's child, so it is not laid out — with every level nested in it —
  // again. Released with the solve.
  const children = new Map<string, TableLayout>();
  const childAt = (origin: PagePoint): TableLayout => {
    const key = JSON.stringify(origin);
    const known = children.get(key);
    if (known) return known;
    const child = layoutNestedWhole(nested, nestedWholeContext(context, nested, widthPt, origin));
    children.set(key, child);
    return child;
  };
  const originOf = (resolved: R, child: TableLayout): PagePoint => Object.freeze({
    xPt: resolved.placement.xPt - child.flowBounds.xPt,
    yPt: resolved.placement.yPt - child.flowBounds.yPt,
  });
  type Pass = Readonly<{ resolution: R; origin: PagePoint }>;
  try {
    return convergeExactState<Pass>({
      step: (previous) => {
        const origin = previous?.origin ?? originOf(resolveWith(nested.layout), nested.layout);
        const child = childAt(origin);
        const resolution = resolveWith(child);
        return Object.freeze({ resolution, origin: originOf(resolution, child) });
      },
      stateOf: (pass) => JSON.stringify(pass.origin),
      // Resource guard only; exact equality determines acceptance.
      limit: scaleInternalLimit(TABLE_CONVERGENCE_PASS_LIMIT, layoutLimitScaleOf(context.services)),
    }).value.resolution;
  } catch (error) {
    if (error instanceof ExactConvergenceError) {
      throw new LayoutInvariantError(
        'NON_CONVERGENCE',
        `positioned child page placement did not converge (${error.reason}; ${error.states.length} states)`,
      );
    }
    throw error;
  }
}

/** WORD_AUTHORED_ROW_HEIGHT_PAGE_BOUNDARY: the height of one part of a row
 * that is cut over pages. The atLeast minimum holds for each part. A row that
 * refers to a footnote is unmeasured and keeps parts as high as their
 * content, as does a part in a band the minimum does not fit. Where the
 * minimum counts once for the whole row (minimumOfWholeRow), its first part
 * takes it. */
function rowPartHeight(
  source: RetainedTableAcquisition,
  row: TableRowLayoutInput,
  rowFragmentIndex: number,
  bandPt: number,
): Pick<TableRowLayoutInput, 'heightPt' | 'heightRule'> {
  return row.heightRule === 'atLeast' && (row.heightPt ?? 0) <= bandPt + EPSILON_PT
    && (rowFragmentIndex === 0 || row.minimumOfWholeRow !== true) && !rowRefersToFootnote(source, row)
    ? { heightPt: row.heightPt, heightRule: 'atLeast' }
    : { heightPt: null, heightRule: 'auto' };
}

function remainingRowAtCursor(
  source: RetainedTableAcquisition,
  row: TableRowLayoutInput,
  cursor: TableFragmentCursor,
  context: TableFragmentContext,
  requiredAnchorByCell: ReadonlyMap<string, number>,
): TableRowLayoutInput {
  // The nested tables follow the row's WORD_OVER_BAND_CELL_UNIT decision
  // (partialRow).
  const rowContext = cellUnitRowContext(source, row, context);
  return {
    ...row,
    ...rowPartHeight(source, row, cursor.rowFragmentIndex, context.freshPageHeightPt),
    cells: row.cells.map((cell, cellIndex) => {
      const cellCursor = cursor.cells[cellIndex] ?? emptyCellCursor();
      return {
        ...cell,
        blocks: cell.blocks.slice(cellCursor.blockIndex).map((block, blockOffset) => {
          if (blockOffset === 0 && cellCursor.nestedCursor && block.layout.kind === 'table') {
            const nested = source.nestedById[block.layout.id];
            if (nested) {
              const remaining = takeTableFragment(
                nested,
                cellCursor.nestedCursor,
                nestedTableFragmentContext(
                  source,
                  cell,
                  rowContext,
                  context.freshPageHeightPt,
                  context.freshPageHeightPt,
                  block,
                ),
              );
              const requiredAnchor = requiredAnchorByCell.get(cell.id);
              if (remaining.nextCursor && requiredAnchor !== undefined
                && block.sourceBlockIndex < requiredAnchor) {
                throw new Error(
                  'Floating table anchor cannot follow an incomplete nested-table candidate',
                );
              }
              if (remaining.fragment) return { ...block, layout: remaining.fragment };
            }
          }
          const paragraph = blockOffset === 0 && cellCursor.paragraphLineStart > 0
            ? paragraphAtCut(row, cell, cellCursor, context) : null;
          if (!paragraph) return block;
          return {
            ...block,
            layout: paragraphSlice(
              paragraph,
              cellCursor.paragraphLineStart,
              paragraph.lines.length,
              context,
            ),
          };
        }),
      };
    }),
  };
}

/**
 * Where a row being prepared is laid out: `candidate` (the row as prepared so
 * far; `remaining`, its remainder at the preparing fragment's cursor) as the
 * layout holding it lays it out, and the input that layout is given for it.
 */
type RowTrack = (
  candidate: TableRowLayoutInput,
  remaining: TableRowLayoutInput,
) => Readonly<{ input: TableRowLayoutInput; row: TableRowLayout }>;

/** The remainder laid out by itself `offsetPt` below the table's top: a
 * first estimate of a fragment row's track, before any materialization of
 * the fragment is known ({@link takeTableFragment}). */
function aloneRowTrack(
  source: RetainedTableAcquisition,
  context: TableFragmentContext,
  offsetPt: number,
): RowTrack {
  const rowPlacement: FlowBlockPlacement = {
    ...context.placement,
    cursor: { ...context.placement.cursor, yPt: context.placement.cursor.yPt + offsetPt },
  };
  return (_candidate, remaining) => {
    const laidOut = layoutTable({
      ...source.input,
      id: `${source.input.id}:float-probe:${context.page.occurrenceId}:${remaining.logicalRowIndex}`,
      rows: [remaining],
    }, rowPlacement, context.services).layout;
    const row = laidOut.rows[0];
    if (!row) throw new LayoutInvariantError('INVALID_REFERENCE', 'row track lost its row');
    return { input: remaining, row };
  };
}

/** The geometry a row is materialized in, independent of its cells'
 * content: its box and each cell's box (a merge owner's reaching the merge's
 * last row). Equal keys place one candidate's content identically, every
 * vAlign offset and block position included (table.ts materializeTableRow
 * reads nothing else of the tracks for them). */
function rowTrackKey(row: TableRowLayout): string {
  return JSON.stringify([row.flowBounds, row.cells.map((cell) => cell.flowBounds)]);
}

/**
 * The row's own §17.4.57 positioned children given final frames, their
 * anchor paragraphs re-acquired around them, to an exact fixed point. Every
 * anchor and column frame is read from the candidate as `track` lays it out
 * (the caller's final tracks of the row, or an estimate the caller checks
 * against them). `seed`, a previous resolution of these children in that
 * caller's solve, only starts the iteration: the accepted row is still the
 * one whose resolution, read from its own track, is the one it was
 * re-acquired with. Starting from the unwrapped row instead, a centered or
 * bottom-aligned cell whose wrapped content fills its track would approach
 * that fixed point without reaching it (each wrap moves the anchor a part of
 * the way).
 */
function finalFrameRow(
  source: RetainedTableAcquisition,
  row: TableRowLayoutInput,
  ownership: TableFragmentOwnership,
  track: RowTrack,
  context: TableFragmentContext,
  registry: readonly FloatRegistryEntryPt[],
  nextParagraphId: number,
  cursor: TableFragmentCursor,
  ownsAnchorStart: (
    occurrence: RetainedTableAcquisition['floatingTables'][number],
  ) => boolean,
  seed: readonly ResolvedFloatingTablePlacementLayout[] = [],
): Readonly<{
  row: TableRowLayoutInput;
  resolved: readonly ResolvedFloatingTablePlacementLayout[];
  registry: readonly FloatRegistryEntryPt[];
  nextParagraphId: number;
}> {
  const frames = context.floatingTableFrames;
  const reacquire = context.reacquirePageDependentBlock;
  const sourceRow = sourceRowFor(source, row.logicalRowIndex);
  if (!frames || !reacquire || !sourceRow) {
    return { row, resolved: [], registry, nextParagraphId };
  }
  // The row's own children, in source order (cell ids are unique).
  const { byHostCell } = floatingTableIndexOf(source);
  const occurrences = sourceRow.cells
    .flatMap((cell) => byHostCell.get(cell.id) ?? [])
    .sort((left, right) => left - right)
    .map((index) => source.floatingTables[index]!)
    .filter((occurrence) => ownsAnchorStart(occurrence));
  if (occurrences.length === 0) return { row, resolved: [], registry, nextParagraphId };
  const requiredAnchorByCell = new Map<string, number>();
  for (const occurrence of occurrences) {
    requiredAnchorByCell.set(
      occurrence.hostCellId,
      Math.min(
        requiredAnchorByCell.get(occurrence.hostCellId) ?? Number.POSITIVE_INFINITY,
        occurrence.anchorBlockIndex,
      ),
    );
  }

  const translation = context.finalPlacementTranslationPt ?? { xPt: 0, yPt: 0 };
  const placementFor = (
    occurrence: RetainedTableAcquisition['floatingTables'][number],
    laidOut: TableRowLayout,
    rowInput: TableRowLayoutInput,
  ): FloatingTablePlacementLayout | null => {
    // A track may lay out a fragment's cut of the row, whose cells carry
    // fragment ids: cells correspond by position, as the source row's do.
    const cellIndex = sourceRow.cells.findIndex((cell) => cell.id === occurrence.hostCellId);
    const laidOutCell = laidOut.cells[cellIndex];
    const selectedCell = rowInput.cells[cellIndex];
    const blockIndex = selectedCell?.blocks.findIndex((block) => (
      block.sourceBlockIndex === occurrence.anchorBlockIndex
    )) ?? -1;
    const anchorBlock = blockIndex < 0 ? undefined : laidOutCell?.blocks[blockIndex];
    const child = source.nestedById[occurrence.tableId]?.layout;
    if (!laidOutCell || !anchorBlock || !child) return null;
    return Object.freeze({
      kind: 'floating-table-placement' as const,
      occurrenceId: [
        context.page.occurrenceId,
        occurrence.hostCellId,
        occurrence.sourceBlockIndex,
        occurrence.tableId,
      ].join(':'),
      ownership,
      physicalPageIndex: context.page.physicalPageIndex,
      displayPageNumber: context.page.displayPageNumber,
      ...occurrence,
      columnBounds: Object.freeze({
        xPt: laidOutCell.contentBounds.xPt + translation.xPt,
        yPt: laidOutCell.contentBounds.yPt + translation.yPt,
        widthPt: laidOutCell.contentBounds.widthPt,
        heightPt: laidOutCell.contentBounds.heightPt,
      }),
      anchorBounds: Object.freeze({
        xPt: laidOutCell.contentBounds.xPt + translation.xPt,
        yPt: laidOutCell.flowBounds.yPt + anchorBlock.offsetPt + translation.yPt,
        widthPt: anchorBlock.layout.flowBounds.widthPt,
        heightPt: anchorBlock.layout.flowBounds.heightPt,
      }),
      child,
    });
  };

  const resolveCandidate = (
    candidate: TableRowLayoutInput,
    previous: readonly ResolvedFloatingTablePlacementLayout[] = [],
  ) => {
    const laidOut = track(
      candidate,
      remainingRowAtCursor(source, candidate, cursor, context, requiredAnchorByCell),
    );
    let transaction = beginFloatingTablePlacementTransaction(
      registry,
      nextParagraphId,
      context.floatingTableRegistry?.coordinateSpace ?? 'logical-page-points',
      context.floatingTableRegistry?.flowDomainId ?? source.input.flowDomainId,
    );
    const resolved: ResolvedFloatingTablePlacementLayout[] = [];
    for (const occurrence of occurrences) {
      // Every owned occurrence gets its final frame, a text/text one too: no
      // later step places an unresolved nested occurrence on the page (only
      // resolved placements are painted). A text axis keeps the offset its
      // acquisition registered against the cell flow (acquiredTextOffsetPt),
      // so the anchor paragraphs' acquired wrap is unchanged.
      // A child that pushed its own anchor off the cut of the row stays where
      // it was placed: dropping it would bring the anchor back.
      const placement = placementFor(occurrence, laidOut.row, laidOut.input)
        ?? previous.find((placed) => (
          occurrenceSelectionKey(placed.source) === occurrenceSelectionKey(occurrence)))?.source;
      if (!placement) continue;
      const resolveWith = (child: TableLayout) => resolveFloatingTablePlacementInTransaction(
        child === placement.child ? placement : Object.freeze({ ...placement, child }),
        {
          page: frames.page,
          margin: frames.margin,
          text: {
            xPt: placement.columnBounds?.xPt ?? placement.anchorBounds.xPt,
            yPt: placement.anchorBounds.yPt,
            widthPt: placement.columnBounds?.widthPt ?? placement.anchorBounds.widthPt,
            heightPt: placement.anchorBounds.heightPt,
          },
        },
        transaction,
      );
      const resolution = resolveFinalFrameChild(source, occurrence, context, resolveWith);
      resolved.push(resolution.placement);
      transaction = resolution.transaction;
    }
    return { resolved: Object.freeze(resolved), transaction };
  };
  const reacquireCandidate = (
    resolved: readonly ResolvedFloatingTablePlacementLayout[],
  ): TableRowLayoutInput => ({
    ...row,
    cells: row.cells.map((cell, logicalCellIndex) => ({
      ...cell,
      blocks: cell.blocks.map((block) => {
        const exclusions = resolved.filter((placement) => (
          placement.source.hostCellId === cell.id
          && placement.source.anchorBlockIndex === block.sourceBlockIndex
        )).map((placement) => Object.freeze({
          xPt: placement.exclusionBounds.xPt - placement.source.anchorBounds.xPt,
          yPt: placement.exclusionBounds.yPt - placement.source.anchorBounds.yPt,
          widthPt: placement.exclusionBounds.widthPt,
          heightPt: placement.exclusionBounds.heightPt,
        }));
        if (exclusions.length === 0 || block.layout.kind !== 'paragraph') return block;
        const layout = reacquire({
          logicalRowIndex: row.logicalRowIndex,
          logicalCellIndex,
          sourceBlockIndex: block.sourceBlockIndex,
          ownership,
          page: context.page,
          ...repeatedHeaderFieldPage(ownership, context, row),
          acquired: block.layout,
          ...(cell.verticalText ? { verticalCellMode: cell.verticalText.mode } : {}),
          ...(cell.verticalText && row.heightRule === 'exact' ? { verticalCellExactRow: true as const } : {}),
          ...(cell.anchorCellContentHeightPt !== undefined ? { anchorCellContentHeightPt: cell.anchorCellContentHeightPt } : {}),
          ...(cell.splitRowFragment ? { splitRowFragment: true as const } : {}),
          floatingTableExclusions: Object.freeze(exclusions),
        });
        return { ...block, layout };
      }),
    })),
  });
  const convergenceKey = (
    candidate: TableRowLayoutInput,
    resolved: readonly ResolvedFloatingTablePlacementLayout[],
  ) => JSON.stringify({
    blocks: candidate.cells.map((cell) => cell.blocks.map((block) => ({
      sourceBlockIndex: block.sourceBlockIndex,
      layout: block.layout,
    }))),
    placements: resolved,
  });

  // A seed resolution of children this row no longer owns is not used.
  const owned = new Set(occurrences.map(occurrenceSelectionKey));
  const seeded = seed.filter((placement) => owned.has(occurrenceSelectionKey(placement.source)));
  let initialResolved: readonly ResolvedFloatingTablePlacementLayout[] = seeded;
  if (seeded.length === 0) {
    initialResolved = resolveCandidate(row).resolved;
    if (initialResolved.length === 0) return { row, resolved: [], registry, nextParagraphId };
  }
  type Pass = Readonly<{
    candidate: TableRowLayoutInput;
    resolution: ReturnType<typeof resolveCandidate>;
    state: string;
  }>;
  try {
    const result = convergeExactState<Pass>({
      seedState: convergenceKey(row, initialResolved),
      step: (previous) => {
        const placed = previous?.resolution.resolved ?? initialResolved;
        const candidate = reacquireCandidate(placed);
        const resolution = resolveCandidate(candidate, placed);
        return Object.freeze({
          candidate,
          resolution,
          state: convergenceKey(candidate, resolution.resolved),
        });
      },
      stateOf: (pass) => pass.state,
      // Resource guard only; exact equality/cycle detection determines
      // correctness and no last candidate is accepted on exhaustion.
      limit: scaleInternalLimit(TABLE_CONVERGENCE_PASS_LIMIT, layoutLimitScaleOf(context.services)),
    }).value;
    return {
      row: result.candidate,
      resolved: result.resolution.resolved,
      registry: Object.freeze([
        ...result.resolution.transaction.base,
        ...result.resolution.transaction.delta,
      ]),
      nextParagraphId: result.resolution.transaction.nextParagraphId,
    };
  } catch (error) {
    if (error instanceof ExactConvergenceError) {
      throw new LayoutInvariantError(
        'NON_CONVERGENCE',
        `floating table final-frame reflow did not converge (${error.reason}; ${error.states.length} states)`,
      );
    }
    throw error;
  }
}

function selectedOwnsOccurrence(
  source: RetainedTableAcquisition,
  selection: SelectedRow,
  occurrence: Pick<FloatingTablePlacementLayout, 'hostCellId' | 'anchorBlockIndex'>,
): boolean {
  const sourceRow = sourceRowFor(source, selection.logicalRowIndex);
  const cellIndex = sourceRow?.cells.findIndex(
    (cell) => cell.id === occurrence.hostCellId,
  ) ?? -1;
  return cellIndex >= 0 && (selection.ranges[cellIndex]?.some((range) => (
    range.blockIndex === occurrence.anchorBlockIndex
      && (range.kind === 'whole'
        || (range.kind === 'paragraph' && range.lineStart === 0)
        || (range.kind === 'nested-table' && range.childFragmentIndex === 0))
  )) ?? false);
}

function occurrenceSelectionKey(
  occurrence: Pick<FloatingTablePlacementLayout, 'hostCellId' | 'sourceBlockIndex' | 'tableId'>,
): string {
  return `${occurrence.hostCellId}:${occurrence.sourceBlockIndex}:${occurrence.tableId}`;
}

function selectedOccurrenceKeys(
  source: RetainedTableAcquisition,
  selection: SelectedRow,
): ReadonlySet<string> {
  return new Set(source.floatingTables.filter((occurrence) => (
    selectedOwnsOccurrence(source, selection, occurrence)
  )).map(occurrenceSelectionKey));
}

function sameStringSet(left: ReadonlySet<string>, right: ReadonlySet<string>): boolean {
  return left.size === right.size && [...left].every((item) => right.has(item));
}

function selectedWholeRow(
  row: TableRowLayoutInput,
  ownership: TableFragmentOwnership,
  fragmentIndex = 0,
  clipAtPageEnd = false,
  resolvedFloatingTables: readonly ResolvedFloatingTablePlacementLayout[] = [],
): SelectedRow {
  return {
    wholeSource: ownership === 'source' && fragmentIndex === 0 && !clipAtPageEnd,
    input: row,
    logicalRowIndex: row.logicalRowIndex,
    fragmentIndex,
    ownership,
    ranges: rowRanges(row),
    ...(clipAtPageEnd ? { clipAtPageEnd: true } : {}),
    ...(resolvedFloatingTables.length ? { resolvedFloatingTables } : {}),
  };
}

function paragraphSlice(
  paragraph: ParagraphLayout,
  start: number,
  end: number,
  context: TableFragmentContext,
): ParagraphLayout {
  const policy = noteOverflowPolicyOf(context.services);
  const workSource = noteRecoveryOwnerOf(context.services) ?? paragraph.source;
  policy?.chargeWork(workSource, end - start);
  for (let i = start; i < end; i++) policy?.chargeWork(workSource, paragraph.lines[i]!.placements.length);
  return sliceParagraphLayout(paragraph, engineContinuation({
    lineStart: start,
    lineEnd: end,
    continuesFromPrevious: start > 0,
    continuesOnNext: end < paragraph.lines.length,
  }));
}

function selectParagraph(
  paragraph: ParagraphLayout,
  sourceBlock: TableCellBlockInput,
  start: number,
  selectedBlocks: readonly TableCellBlockInput[],
  availableHeightPt: number,
  freshAvailableHeightPt: number,
  canGainPageSpace: boolean,
  context: TableFragmentContext,
  overflowFirstUnit = false,
  containmentLimitPt = Number.POSITIVE_INFINITY,
  /** Flow content precedes the paragraph in this cell fragment. Blocks that
   * own no cell flow (TableCellBlockInput.ownsNoCellFlow) are not content. */
  followsFlowContent = selectedBlocks.some((block) => block.ownsNoCellFlow !== true),
): Readonly<{
  block: TableCellBlockInput | null;
  range: BlockContinuationRange | null;
  lineEnd: number;
  advancePt: number;
}> {
  let selected: ParagraphLayout | null = null;
  let lineEnd = start;
  for (let candidateEnd = start + 1; candidateEnd <= paragraph.lines.length; candidateEnd += 1) {
    const candidate = paragraphSlice(paragraph, start, candidateEnd, context);
    const candidateBlock = { ...sourceBlock, layout: candidate };
    noteOverflowPolicyOf(context.services)?.chargeWork(noteRecoveryOwnerOf(context.services) ?? paragraph.source, selectedBlocks.length);
    if (measureTableCellBlockFlowHeightPt([...selectedBlocks, candidateBlock], containmentLimitPt)
      > availableHeightPt + EPSILON_PT) break;
    lineEnd = candidateEnd;
  }
  // A fresh note band cannot gain space by relocating an over-tall unit.
  // Retain exactly its first complete line; later lines keep their cursor,
  // rather than being clipped below that indivisible unit on the same page.
  if (lineEnd === start && overflowFirstUnit && start < paragraph.lines.length) lineEnd = start + 1;
  if (lineEnd === start) return { block: null, range: null, lineEnd: start, advancePt: 0 };
  const canRelocate = start === 0 && (followsFlowContent || canGainPageSpace);
  // §17.3.1.14 / §17.3.1.44 apply to cell paragraphs too. The selected
  // line count is the retained paragraph's count; no substitute-font or
  // manual-break-specific compatibility rule changes it here.
  if (sourceBlock.keepLines === true
    && lineEnd < paragraph.lines.length
    && canRelocate
    && measureTableCellBlockFlowHeightPt([{ ...sourceBlock, layout: paragraph }], containmentLimitPt)
      <= freshAvailableHeightPt + EPSILON_PT) {
    return { block: null, range: null, lineEnd: start, advancePt: 0 };
  }
  for (;;) {
    const widow = adjustForWidowOrphan({
      widowControl: sourceBlock.widowControl === true,
      start,
      end: lineEnd,
      totalLines: paragraph.lines.length,
      canRelocate,
    });
    if (widow.kind === 'relocate') {
      return { block: null, range: null, lineEnd: start, advancePt: 0 };
    }
    if (widow.kind !== 'dropLastLine') break;
    lineEnd -= 1;
  }
  selected = paragraphSlice(paragraph, start, lineEnd, context);
  return {
    block: { ...sourceBlock, layout: selected },
    range: { kind: 'paragraph', blockIndex: sourceBlock.sourceBlockIndex, lineStart: start, lineEnd },
    lineEnd,
    advancePt: selected.advancePt,
  };
}

/**
 * The nested fragments taken while one row of one selection pass is
 * selected, by nested block: across the row's selections (its cut probes,
 * its selection, the re-selection after its positioned children are placed)
 * and, inside each, across the fresh-band re-selection, which takes the
 * nested tables in the very context of the first selection (a nested table
 * is not told of it).
 *
 * A nested fragment depends on its table, its cursor, the band the cell has
 * left for it, the table's own fresh band and the fragment context, which
 * carries the nested block's page origin (keyed by the block itself). Within
 * the row all selections share that context, so a nested block reached again
 * with the same cursor and the same two bands is the fragment already taken,
 * not fragmented again. A candidate row whose nested block was placed anew
 * (another origin) holds another block and is taken anew. Without this each
 * level repeats every level below it per selection, and a chain of nested
 * tables costs work exponential in its depth; with it, one take per level.
 */
type NestedTakes = Map<TableCellBlockInput, Readonly<{
  cursor: TableFragmentCursor | null;
  remainingPt: number;
  freshPt: number;
  result: TableFragmentResult;
}>>;

function selectCell(
  source: RetainedTableAcquisition,
  cell: TableCellLayoutInput,
  cursor: TableCellFragmentCursor,
  availableContentHeightPt: number,
  freshAvailableContentHeightPt: number,
  canGainPageSpace: boolean,
  context: TableFragmentContext,
  nestedTakes: NestedTakes,
  /** Set by the row's fresh-band re-selection
   * (LIBRARY_OVER_PAGE_TABLE_CELL_UNIT_CLIP): the containment limit of
   * measureTableCellBlockFlowHeightPt, and this cell's first unit is retained
   * even when it is taller than the band. It governs this cell's own units
   * only. A table nested in the cell is not told: it is fragmented in its own
   * context and, starting its own fresh band here, recovers its own blocked
   * units there, clipped and top-aligned like this row. */
  recoveryContainmentLimitPt?: number,
  /** nestedTableFragmentContext. */
  parentRowCanBeWhole = true,
): SelectedCell {
  const containmentLimitPt = recoveryContainmentLimitPt ?? Number.POSITIVE_INFINITY;
  const retainsFirstUnit = !canGainPageSpace && (
    recoveryContainmentLimitPt !== undefined || context.oversizedCellPolicy === 'overflow-first-unit'
  );
  if (cell.verticalMerge === 'continue') {
    return { input: cell, range: [], next: cursor, complete: true, wholeSource: true };
  }
  if (cell.verticalText) {
    // ECMA-376 §17.4.72: rotated lines run along the row, so the block axis
    // is the cell width and cannot be sliced across a page break. The first
    // fragment owns the whole rotated content, acquired again at that
    // fragment's length (WORD_ROTATED_CELL_BROKEN_ROW).
    const atStart = cursor.blockIndex === 0 && cursor.paragraphLineStart === 0;
    return {
      input: { ...cell, blocks: atStart ? cell.blocks : [] },
      range: atStart
        ? cell.blocks.map((block) => ({ kind: 'whole' as const, blockIndex: block.sourceBlockIndex }))
        : [],
      next: Object.freeze({
        blockIndex: cell.blocks.length,
        paragraphLineStart: 0,
        nestedCursor: null,
        nestedFragmentIndex: 0,
      }),
      complete: true,
      wholeSource: atStart,
    };
  }
  const blocks: TableCellBlockInput[] = [];
  const range: BlockContinuationRange[] = [];
  let blockIndex = cursor.blockIndex;
  let paragraphLineStart = cursor.paragraphLineStart;
  let nestedCursor = cursor.nestedCursor;
  let nestedFragmentIndex = cursor.nestedFragmentIndex;
  // Paragraph and whole blocks selected from the cell's start to its end are
  // the source's; a nested table's fragment is only when its own pass says so.
  let wholeSource = blockIndex === 0 && paragraphLineStart === 0 && nestedCursor === null;
  let cutParagraph: ParagraphLayout | undefined;
  let clipsAuthoredTrack = false;
  let wholePastBand = false;
  let exactRowPastBand = false;
  let cellUnitPastBand = false;
  // Blocks that own no cell flow (a swallowed hidden or structural trailing
  // paragraph) ride along with the selection but are not content: they never
  // make a fragment non-empty for first-unit recovery, relocation or progress.
  let flowBlockCount = 0;

  while (blockIndex < cell.blocks.length) {
    context.chargeSourceScan?.(1);
    const sourceBlock = cell.blocks[blockIndex]!;
    const child = sourceBlock.layout;
    if (child.kind === 'paragraph') {
      if (sourceBlock.ownsNoCellFlow) {
        blocks.push(sourceBlock);
        range.push({ kind: 'whole', blockIndex: sourceBlock.sourceBlockIndex });
        blockIndex += 1;
        paragraphLineStart = 0;
        continue;
      }
      // A retained paragraph may legitimately own no paintable lines. It is
      // still a source block and must advance the cell cursor; asking the line
      // slicer for a first line can never make progress from an empty array.
      if (child.lines.length === 0) {
        if (measureTableCellBlockFlowHeightPt([...blocks, sourceBlock], containmentLimitPt)
          > availableContentHeightPt + EPSILON_PT
          && !(retainsFirstUnit && flowBlockCount === 0)) break;
        blocks.push(sourceBlock);
        flowBlockCount += 1;
        range.push({ kind: 'whole', blockIndex: sourceBlock.sourceBlockIndex });
        blockIndex += 1;
        paragraphLineStart = 0;
        continue;
      }
      const selected = selectParagraph(
        child,
        sourceBlock,
        paragraphLineStart,
        blocks,
        availableContentHeightPt,
        freshAvailableContentHeightPt,
        canGainPageSpace,
        context,
        retainsFirstUnit && flowBlockCount === 0,
        containmentLimitPt,
        flowBlockCount > 0,
      );
      if (!selected.block || !selected.range) break;
      blocks.push(selected.block);
      flowBlockCount += 1;
      range.push(selected.range);
      if (selected.lineEnd < child.lines.length) {
        paragraphLineStart = selected.lineEnd;
        cutParagraph = child;
        break;
      }
      blockIndex += 1;
      paragraphLineStart = 0;
      continue;
    }

    const nested = source.nestedById[child.id];
    if (nested) {
      const remainingPt = Math.max(
        0,
        availableContentHeightPt - measureTableCellBlockFlowHeightPt(blocks, containmentLimitPt),
      );
      const taken = nestedTakes.get(sourceBlock);
      const nestedResult = taken && taken.cursor === nestedCursor
        && taken.remainingPt === remainingPt && taken.freshPt === freshAvailableContentHeightPt
        ? taken.result
        : takeTableFragment(
          nested,
          nestedCursor ?? startTableFragmentCursor(),
          nestedTableFragmentContext(
            source, cell, context, remainingPt, freshAvailableContentHeightPt, sourceBlock,
            parentRowCanBeWhole,
          ),
        );
      nestedTakes.set(sourceBlock, {
        cursor: nestedCursor, remainingPt, freshPt: freshAvailableContentHeightPt, result: nestedResult,
      });
      if (!nestedResult.fragment) break;
      if (nestedResult.wholeSource !== true) wholeSource = false;
      if (nestedResult.clipsAuthoredTrack === true) clipsAuthoredTrack = true;
      if (nestedResult.wholePastBand === true) wholePastBand = true;
      if (nestedResult.exactRowPastBand === true) exactRowPastBand = true;
      if (nestedResult.cellUnitPastBand === true) cellUnitPastBand = true;
      blocks.push({ layout: nestedResult.fragment, sourceBlockIndex: sourceBlock.sourceBlockIndex });
      flowBlockCount += 1;
      range.push({
        kind: 'nested-table',
        blockIndex: sourceBlock.sourceBlockIndex,
        childFragmentIndex: nestedFragmentIndex,
      });
      if (nestedResult.nextCursor) {
        nestedCursor = nestedResult.nextCursor;
        nestedFragmentIndex += 1;
        break;
      }
      blockIndex += 1;
      nestedCursor = null;
      nestedFragmentIndex = 0;
      // A nested unit painted past its band (WORD_OVER_BAND_EXACT_ROW,
      // WORD_OVER_BAND_CELL_UNIT) ends the cell on this page: what follows
      // it, the paragraph that ends the cell included although it owns no
      // flow, starts the next page. Measured in mode 15 where this cell's
      // own row takes WORD_OVER_BAND_CELL_UNIT; elsewhere (a page of several
      // columns, a footnoted row, before mode 15) the cell goes on as before.
      if (context.overBandCellUnit === 'unclipped'
        && (nestedResult.exactRowPastBand === true || nestedResult.cellUnitPastBand === true)) break;
      continue;
    }

    if (measureTableCellBlockFlowHeightPt([...blocks, sourceBlock], containmentLimitPt)
      > availableContentHeightPt + EPSILON_PT) break;
    blocks.push(sourceBlock);
    flowBlockCount += 1;
    range.push({ kind: 'whole', blockIndex: sourceBlock.sourceBlockIndex });
    blockIndex += 1;
  }

  const complete = blockIndex >= cell.blocks.length;
  if (!complete && flowBlockCount === 0) {
    // Only no-flow blocks were taken before content that does not fit: the
    // cell made no progress, and the next fragment takes those blocks again.
    return {
      input: { ...cell, blocks: [] },
      range: [],
      next: cursor,
      complete: false,
      wholeSource: false,
    };
  }
  return {
    input: { ...cell, blocks },
    range,
    next: Object.freeze({
      blockIndex, paragraphLineStart, nestedCursor, nestedFragmentIndex,
      ...(cutParagraph ? { cutParagraph } : {}),
    }),
    complete,
    wholeSource: wholeSource && complete,
    ...(clipsAuthoredTrack ? { clipsAuthoredTrack: true as const } : {}),
    ...(wholePastBand ? { wholePastBand: true as const } : {}),
    ...(exactRowPastBand ? { exactRowPastBand: true as const } : {}),
    ...(cellUnitPastBand ? { cellUnitPastBand: true as const } : {}),
  };
}

/** The block extent every fragment of the row spends on its cell margins
 * (§17.4.68), before any content. */
function rowMarginsPt(row: TableRowLayoutInput): number {
  return Math.max(0, ...row.cells.map((cell) => cell.margins.topPt + cell.margins.bottomPt));
}

/** A lower bound of the block extent of every unit of a whole cell, from its
 * first (WORD_OVER_BAND_CELL_UNIT): a paragraph line charges at least its
 * advance, an exact nested row its authored track, any other nested row at
 * least one of its lines. A unit without such a bound (a paragraph without
 * lines, rotated text) gives 0; a block that owns no cell flow is no unit.
 * Scanned once per cell and cached; the lines of a paragraph are read once
 * per immutable layout, since a cell holding a page-dependent block is a
 * new object on every page (rowForOccurrence) while its other paragraphs
 * keep their layouts. */
const cellUnitMinimumCache = new WeakMap<TableCellLayoutInput, number>();
const paragraphUnitMinimumCache = new WeakMap<ParagraphLayout, number>();

function paragraphUnitMinimumPt(paragraph: ParagraphLayout): number {
  const cached = paragraphUnitMinimumCache.get(paragraph);
  if (cached !== undefined) return cached;
  let minimumPt = paragraph.lines.length === 0 ? 0 : Number.POSITIVE_INFINITY;
  for (const line of paragraph.lines) minimumPt = Math.min(minimumPt, line.advancePt);
  paragraphUnitMinimumCache.set(paragraph, minimumPt);
  return minimumPt;
}
const nestedTableUnitMinimumCache = new WeakMap<RetainedTableAcquisition, number>();

export function cellUnitMinimumPt(source: RetainedTableAcquisition, cell: TableCellLayoutInput): number {
  const cached = cellUnitMinimumCache.get(cell);
  if (cached !== undefined) return cached;
  let minimumPt = Number.POSITIVE_INFINITY;
  for (const block of cell.blocks) {
    const child = block.layout;
    if (cell.verticalText) minimumPt = 0;
    else if (child.kind === 'paragraph') {
      if (block.ownsNoCellFlow) continue;
      minimumPt = Math.min(minimumPt, paragraphUnitMinimumPt(child));
    } else {
      const nested = source.nestedById[child.id];
      minimumPt = Math.min(minimumPt, nested ? nestedTableUnitMinimumPt(nested) : 0);
    }
  }
  cellUnitMinimumCache.set(cell, minimumPt);
  return minimumPt;
}

/** The least unit bound of every row of a nested table. */
function nestedTableUnitMinimumPt(nested: RetainedTableAcquisition): number {
  const cached = nestedTableUnitMinimumCache.get(nested);
  if (cached !== undefined) return cached;
  let minimumPt = Number.POSITIVE_INFINITY;
  for (const row of nested.input.rows) {
    if (row.heightRule === 'exact') {
      minimumPt = Math.min(minimumPt, row.heightPt ?? 0);
      continue;
    }
    for (const nestedCell of row.cells) minimumPt = Math.min(minimumPt, cellUnitMinimumPt(nested, nestedCell));
  }
  nestedTableUnitMinimumCache.set(nested, minimumPt);
  return minimumPt;
}

/** The context of a row's cells under WORD_OVER_BAND_CELL_UNIT: `context`
 * where the row takes the rule, `context` without it where it does not
 * (partialRow). */
function cellUnitRowContext(
  source: RetainedTableAcquisition,
  row: TableRowLayoutInput,
  context: TableFragmentContext,
): TableFragmentContext {
  if (context.overBandCellUnit === undefined) return context;
  // Mode 15 decides by the table's header rows, whether or not this fragment
  // repeats them (r6: B alone and unclipped on the page that leaves a 95pt
  // header row out); only an outermost table repeats header rows
  // (repeatedHeaderRowAdmission is never inherited by a nested one).
  const belowHeaderRows = context.repeatedHeaderRowAdmission !== undefined
    && source.input.rows[0]?.repeatedHeader === true && !row.repeatedHeader;
  return cellUnitRowEligible(source, row, context.freshPageHeightPt, belowHeaderRows)
    ? context : withoutCellUnit(context);
}

const cellUnitRowEligibility = new WeakMap<TableRowLayoutInput, Map<string, boolean>>();

/** Whether a row takes WORD_OVER_BAND_CELL_UNIT: a property of the whole row,
 * the same for its first fragment and every continuation; the cursor and the
 * current band never enter. Measured for rows of one cell, no cell spacing,
 * no vertical merge and top alignment, whose cell either has every unit,
 * from its first, taller than the content band a fresh page gives the row
 * alone (`freshPageHeightPt` less the row's own cell margins and rules,
 * without repeated header rows), or, below repeated header rows
 * (`belowHeaderRows`), is laid out as the r6 controls are
 * (cellOfMeasuredLines: lines of any mix of heights). Anything else (mixed
 * heights without header rows, cell margins, paragraph spacing, a nested
 * table among units a fresh band holds) is unmeasured and keeps the earlier
 * path. Whether the rule acts is decided where a unit is blocked
 * (partialRow). */
function cellUnitRowEligible(
  source: RetainedTableAcquisition,
  row: TableRowLayoutInput,
  freshPageHeightPt: number,
  belowHeaderRows: boolean,
): boolean {
  const key = `${freshPageHeightPt}|${belowHeaderRows}`;
  let byBand = cellUnitRowEligibility.get(row);
  const cached = byBand?.get(key);
  if (cached !== undefined) return cached;
  let eligible = row.cells.length === 1 && row.cellSpacingPt <= 0
    && row.cells.every((cell) => cell.verticalMerge === 'none' && cell.vAlign === 'top');
  if (eligible) {
    const boundaryInsetsPt = tableRowBoundaryFootprintsPt({
      ...source.input,
      rows: [{ ...row, heightPt: null, heightRule: 'auto' }],
    })[0] ?? 0;
    const fullFreshContentBandPt = Math.max(0, freshPageHeightPt - rowMarginsPt(row) - boundaryInsetsPt);
    eligible = row.cells.every((cell) => {
      const minimumPt = cellUnitMinimumPt(source, cell);
      return minimumPt > fullFreshContentBandPt + EPSILON_PT
        || (belowHeaderRows && cellOfMeasuredLines(cell));
    });
  }
  if (!byBand) {
    byBand = new Map();
    cellUnitRowEligibility.set(row, byBand);
  }
  byBand.set(key, eligible);
  return eligible;
}

const measuredLineCells = new WeakMap<TableCellLayoutInput, boolean>();

/** A cell laid out as the r6 controls of WORD_OVER_BAND_CELL_UNIT below
 * repeated header rows are: no top or bottom cell margin, not rotated, and
 * paragraphs only, each with lines and no space before or after, none of
 * them a block that owns no cell flow (a hidden paragraph). */
function cellOfMeasuredLines(cell: TableCellLayoutInput): boolean {
  // Read once per cell: every fragment of a continued row asks again.
  const cached = measuredLineCells.get(cell);
  if (cached !== undefined) return cached;
  const measured = !cell.verticalText && cell.margins.topPt === 0 && cell.margins.bottomPt === 0
    && cell.blocks.length > 0
    && cell.blocks.every((block) => block.layout.kind === 'paragraph' && block.ownsNoCellFlow !== true
      && block.layout.lines.length > 0
      && block.layout.spacing.beforePt === 0 && block.layout.spacing.afterPt === 0);
  measuredLineCells.set(cell, measured);
  return measured;
}

const contextsWithoutCellUnit = new WeakMap<TableFragmentContext, TableFragmentContext>();

/** `context` without WORD_OVER_BAND_CELL_UNIT, for a row that does not take
 * it: its cells, the cell-ending break after a nested unit and the tables
 * nested in it then all follow the earlier path. */
function withoutCellUnit(context: TableFragmentContext): TableFragmentContext {
  const cached = contextsWithoutCellUnit.get(context);
  if (cached) return cached;
  const { overBandCellUnit: _rowNotEligible, ...rest } = context;
  const stripped = Object.freeze(rest);
  contextsWithoutCellUnit.set(context, stripped);
  return stripped;
}

function cellInSplitRow(cell: TableCellLayoutInput, id: string): TableCellLayoutInput {
  return {
    ...cell,
    id,
    splitRowFragment: true as const,
    blocks: cell.blocks.map((block) => {
      if (block.layout.kind !== 'paragraph') return block;
      const layout = paragraphInSplitRow(block.layout);
      return layout === block.layout ? block : { ...block, layout };
    }),
  };
}

function partialRow(
  source: RetainedTableAcquisition,
  row: TableRowLayoutInput,
  cursor: TableFragmentCursor,
  availableHeightPt: number,
  freshAvailableHeightPt: number,
  canGainPageSpace: boolean,
  context: TableFragmentContext,
  /** Shared by every selection of this row in this pass, all made in
   * `context`. */
  nestedTakes: NestedTakes,
  prefixGeometry?: Readonly<{
    current: (row: TableRowLayoutInput) => TableRowLayout | null;
    fresh: (row: TableRowLayoutInput) => TableRowLayout | null;
  }>,
  /** The authored exact or atLeast height of the row (§17.4.81) exceeds the
   * band offered. */
  authoredTrackExceedsBand = false,
): Readonly<{
  selected: SelectedRow | null;
  next: TableFragmentCursor;
  complete: boolean;
}> {
  const cellCursors = row.cells.map((_, index) => cursor.cells[index] ?? emptyCellCursor());
  // Library cut model: each fragment is materialized as its own grid in which
  // every cell keeps both §17.4.68 margins, a projected segment-opening owner
  // (table.ts projectedMergeRole) included, so each fragment reserves them.
  // Splitting one cell's margins across fragments is not modeled.
  const verticalInsetsPt = rowMarginsPt(row);
  // Standalone reservation for the established path (also the malformed-grid
  // fallback). Measured spaced tables below probe their complete prefix so
  // preceding rows do not retain a second set of standalone edges.
  const separated = row.cellSpacingPt > 0 ? row.spacingGeometry : undefined;
  const spacingInsetsPt = Math.max(0, row.cellSpacingPt) * (separated ? 4 : 2)
    + 2 * (separated?.borderPt ?? 0);
  // The insets are measured on an auto-height track. The standalone path reserves
  // the page-local collapsed top/bottom rules that layoutTable will add.
  const fragmentRow: TableRowLayoutInput = {
    ...row,
    heightPt: null,
    heightRule: 'auto',
  };
  const boundaryInsetsPt = tableRowBoundaryFootprintsPt({
    ...source.input,
    rows: [fragmentRow],
  })[0] ?? 0;
  // WORD_TABLE_CELL_SPACING_GEOMETRY: a partial row follows the same prefix
  // as a whole row. Probe its auto-height box without content: this reserves
  // margins, cell/table borders and gaps while releasing the preceding row's
  // standalone bottom edge. Subtract the complete prefix from the complete
  // band, rather than charging two standalone boxes. The fresh-page probe
  // keeps only the leading headers that will repeat there. This reuses the
  // established geometry; it does not infer another Office page-cut rule.
  const emptyFragmentRow: TableRowLayoutInput | undefined = prefixGeometry && {
    ...fragmentRow,
    cells: fragmentRow.cells.map((cell) => ({ ...cell, blocks: [] })),
  };
  const prefix = emptyFragmentRow && prefixGeometry?.current(emptyFragmentRow);
  const freshPrefix = emptyFragmentRow && prefixGeometry?.fresh(emptyFragmentRow);
  const contentBandPt = prefix
    ? context.availableHeightPt
      - (prefix.flowBounds.yPt + prefix.heightPt - context.placement.cursor.yPt)
    : availableHeightPt - verticalInsetsPt - spacingInsetsPt - boundaryInsetsPt;
  const availableContentHeightPt = Math.max(0, contentBandPt);
  const freshAvailableContentHeightPt = Math.max(
    0,
    freshPrefix
      ? context.freshPageHeightPt
        - (freshPrefix.flowBounds.yPt + freshPrefix.heightPt - context.placement.cursor.yPt)
      : freshAvailableHeightPt - verticalInsetsPt - spacingInsetsPt - boundaryInsetsPt,
  );
  // WORD_OVER_PAGE_CANT_SPLIT_CLIP, before compatibility mode 15: only a row
  // that starts here and is not exact becomes whole with a nested cantSplit
  // row; in any other row the nested row keeps the band-end clip.
  const canBeWhole = cursor.rowFragmentIndex === 0 && cursor.cells.length === 0
    && row.heightRule !== 'exact';
  // WORD_OVER_BAND_CELL_UNIT (mode 15) is decided once for the row, and
  // every use follows from it: the row's own unclipped selection below, the
  // cell-ending break after a nested unit painted past the band
  // (selectCell), and the policy the tables nested in its cells inherit.
  // The decision is the whole row's (cellUnitRowEligible): one cell, no
  // cell spacing, no vertical merge, top alignment, and a cell every unit of
  // which is taller than the content band a fresh page gives the row alone,
  // or, below repeated header rows, a cell laid out as the controls are. Any
  // other row takes the earlier path, and so does everything nested in it.
  // Where the rule acts is decided below, where a unit is blocked on a band
  // no fresh page enlarges.
  const rowContext = cellUnitRowContext(source, row, context);
  const cellUnitRow = rowContext.overBandCellUnit !== undefined;
  const selectCells = (recoveryContainmentLimitPt?: number) => row.cells.map((cell, index) => selectCell(
    source,
    cell,
    cellCursors[index]!,
    availableContentHeightPt,
    freshAvailableContentHeightPt,
    canGainPageSpace,
    rowContext,
    nestedTakes,
    recoveryContainmentLimitPt,
    canBeWhole,
  ));
  const cellMadeProgress = (cell: SelectedCell, index: number) => (
    cell.next.blockIndex !== cellCursors[index]?.blockIndex
    || cell.next.paragraphLineStart !== cellCursors[index]?.paragraphLineStart
    || cell.next.nestedFragmentIndex !== cellCursors[index]?.nestedFragmentIndex
  );
  // A selection is admissible when some cell progresses and, under the
  // compatibility authority that owns the cross-cell cut selection ECMA-376
  // §17.4.6 leaves undefined, no unfinished paragraph cell is left without
  // progress. Nested tables retain their own fragmentation path, but in mode
  // 15 one whose first row waits for its minimum height holds the row
  // (WORD_AUTHORED_ROW_HEIGHT_PAGE_BOUNDARY).
  const holdsRow = (block: ReturnType<typeof nextFlowBlockAt>): boolean => block?.layout.kind === 'paragraph'
    || (block?.layout.kind === 'table' && context.overBandCantSplitRow === 'continue' && canGainPageSpace
      && source.nestedById[block.layout.id]?.input.rows[0]?.heightRule === 'atLeast');
  // A row none of whose cells has anything left to select (no cell at all,
  // or only cells a vertical merge leaves empty, §17.4.84) is complete
  // without progress: in a band no fresh page enlarges, its selection is the
  // row's track alone (§17.4.80), placed by the over-band track rule below
  // (`overBandTrack`) as a row whose content the band holds (#2609). Only on
  // the pass that follows one that could not advance at all
  // (selectsRowsWithoutUnits): elsewhere the row reports no progress, and
  // the row that holds it may still move on (another cell progresses, a
  // later page gives a taller band).
  const admissible = (cells: readonly SelectedCell[]) => (
    cells.some(cellMadeProgress)
    || (!canGainPageSpace && context.selectsRowsWithoutUnits === true && cells.every((cell) => cell.complete)))
    && !wordRelocatesParallelParagraphRowCut({
      compatibility: context.compatibility,
      hasUnfinishedParagraphWithoutProgress: cells.some((cell, index) => (
        !cell.complete
        && !cellMadeProgress(cell, index)
        && holdsRow(nextFlowBlockAt(row.cells[index]!, cellCursors[index]!))
      )),
    });
  let selectedCells = selectCells();
  // WORD_OVER_PAGE_CANT_SPLIT_CLIP, before compatibility mode 15: a nested
  // cantSplit row placed whole past its band makes the row that holds it one
  // whole fragment too, with everything in its cells laid out as on a page
  // with room and no continuation. Measured for a row that starts here; a
  // row already continued from an earlier page keeps its selection.
  // An exact row keeps its authored track and the clip of it, and the row
  // is whole only where the over-band policy governs the fragment and the
  // row itself exceeds the band (tableFragmentPastBandPt).
  if (canBeWhole
    && selectedCells.some((cell) => cell.wholePastBand === true)
    && tableFragmentPastBandPt(
      context.keepsOverBandFragment, paginationRowHeight(source, cursor.rowIndex), availableHeightPt,
    ) > EPSILON_PT) {
    return {
      selected: { ...selectedWholeRow(row, 'source'), wholeSource: false, wholePastBand: true as const },
      next: Object.freeze({ rowIndex: cursor.rowIndex + 1, rowFragmentIndex: 0, cells: Object.freeze([]) }),
      complete: true,
    };
  }
  // `library-over-page-table-cell-unit-clip`: decided after the parallel-cell
  // rule, so a row whose other cells progress is recovered too. Relocating
  // cannot gain space, and the selection would otherwise be empty forever.
  // The re-selection loses as little as possible: a layoutInCell containment
  // interval that no fresh band can hold stops charging admission (its
  // drawing stays cell-owned and is clipped with the row), so the following
  // text keeps flowing; only a unit still taller than the band is retained
  // alone and clipped, as fresh note bands retain theirs.
  const recoversBlockedUnits = !canGainPageSpace
    && context.oversizedCellPolicy !== 'overflow-first-unit'
    && !admissible(selectedCells);
  if (recoversBlockedUnits) selectedCells = selectCells(freshAvailableContentHeightPt);
  if (!admissible(selectedCells)) return { selected: null, next: cursor, complete: false };
  // WORD_OVER_BAND_CELL_UNIT (cellUnitRow above): a row whose next unit no
  // fresh band holds is not clipped at the band end. Not where the recovery
  // left a layoutInCell containment interval out (a drawing taller than the
  // band, clipped with the row in docx-085): that row is clipped as before.
  const unitRule = recoversBlockedUnits && cellUnitRow
    && selectedCells.every((cell) => (
      !tableCellFlowDiscardsContainment(cell.input.blocks, freshAvailableContentHeightPt)
    ));
  // In mode 15 the unit is painted unclipped past the band, which it charges
  // alone, and the row continues on the next page.
  const recoveredPastBand = unitRule && context.overBandCellUnit === 'unclipped';
  const clipsRecoveredUnits = recoversBlockedUnits && !recoveredPastBand;
  const cellUnitPastBand = recoveredPastBand || selectedCells.some((cell) => cell.cellUnitPastBand === true);
  // The same policy for the row's own box: cell margins, spacing and rules
  // that exceed the band leave no content band, so the row charges more than
  // the band whatever is selected, and admission could never place it. A
  // cell that still progresses there (a nested table takes a unit in its own
  // empty band) is not turned away or recovered above. The row asks for a
  // fresh band while one can give it more room, as a row with no progress
  // does; in a band no fresh page enlarges it is placed, and the one clip of
  // materializeFragment keeps it inside the band.
  // tableFragmentPastBandPt: not in a context that keeps an over-band
  // fragment, where the row is selected as before.
  const boxOverBand = tableFragmentPastBandPt(
    context.keepsOverBandFragment, context.availableHeightPt - contentBandPt, context.availableHeightPt,
  ) > EPSILON_PT;
  if (boxOverBand && canGainPageSpace) return { selected: null, next: cursor, complete: false };
  // Whether its units were recovered or not: the flag states the box alone.
  const boxExceedsBand = boxOverBand;
  const complete = selectedCells.every((cell) => cell.complete);
  // An ordinary in-flow body fragment (TableFragmentContext.clipsOverBandTrack):
  // a row whose content the band holds but whose own track does not (an
  // authored exact or atLeast height above the band, §17.4.80) has no line
  // to split at. It asks for a fresh band while one can give it more room,
  // and is clipped at the band end otherwise
  // (LIBRARY_OVER_PAGE_TABLE_CELL_UNIT_CLIP), as a cell unit taller than the
  // band is. Kept whole, it would charge more than any band and admission
  // could never place it (#2495).
  const overBandTrack = context.clipsOverBandTrack === true
    && authoredTrackExceedsBand && complete && cursor.rowFragmentIndex === 0
    && context.oversizedCellPolicy !== 'overflow-first-unit';
  if (overBandTrack && canGainPageSpace) return { selected: null, next: cursor, complete: false };
  // WORD_OVER_BAND_AT_LEAST_ROW: such an atLeast row takes the band as its
  // height and ends there, whole and unclipped.
  if (overBandTrack && row.heightRule === 'atLeast' && context.overBandCellUnit === 'unclipped'
    && availableHeightPt + EPSILON_PT >= context.availableHeightPt
    && !recoversBlockedUnits && !boxOverBand
    && !source.input.rows[cursor.rowIndex + 1]?.cells.some((cell) => cell.verticalMerge === 'continue')
    && !rowRefersToFootnote(source, row)) {
    return {
      selected: {
        ...selectedWholeRow(
          { ...row, heightPt: contentBandPt + verticalInsetsPt, cells: selectedCells.map((cell) => cell.input) }, 'source'),
        wholeSource: false,
      },
      next: Object.freeze({ rowIndex: cursor.rowIndex + 1, rowFragmentIndex: 0, cells: Object.freeze([]) }),
      complete: true,
    };
  }
  // A fragment clipped at the band end must place each admitted unit where
  // admission charged it, or a line admitted inside the band would be
  // painted beyond the clip and lost with the cursor already past it. The
  // cells of a recovered fragment therefore materialize without the
  // containment intervals admission left out (no downward offset for a
  // drawing above the text; the row is floored at the band instead), and
  // the cells of a recovered or over-band row from their top: a centered or
  // bottom vAlign (§17.4.83) would align against the authored track the page
  // cuts, below the part of the row the band shows (library policy). Rotated
  // cells keep their own single-fragment geometry.
  const recovered = <Cell extends TableCellLayoutInput>(cell: Cell): Cell => (
    cell.verticalText || !(recoversBlockedUnits || overBandTrack || boxExceedsBand) ? cell : {
      ...cell,
      vAlign: 'top',
      ...(recoversBlockedUnits ? { recoveryContainmentLimitPt: freshAvailableContentHeightPt } : {}),
    }
  );
  if (complete && cursor.rowFragmentIndex === 0) {
    // The first fragment holds the whole row. The source row stands for it
    // (keeping the row's identity and its acquired blocks) only when the
    // selection is proven to be that row: nothing was recovered here, and
    // every cell selected its source content whole, each nested table at
    // every depth included (TableFragmentResult.wholeSource). Any other
    // selection is the row: a nested table clipped, recovered or reselected
    // anywhere below would otherwise come back at its source extent, with no
    // clip and no continuation, and move the content beside and below it
    // (a centered or bottom-aligned sibling, the following blocks) past the
    // band admission placed it in. The row keeps its own id and authored
    // height either way; it occurs once.
    const wholeSource = !recoversBlockedUnits && !overBandTrack && !boxExceedsBand
      && selectedCells.every((cell) => cell.wholeSource);
    return {
      selected: {
        ...selectedWholeRow(
          wholeSource ? row : { ...row, cells: selectedCells.map((cell) => recovered(cell.input)) },
          'source',
          0,
          clipsRecoveredUnits || overBandTrack,
        ),
        wholeSource,
        ...(boxExceedsBand ? { clipsOverBandBox: true as const } : {}),
        // WORD_OVER_BAND_EXACT_ROW: a nested exact row painted past its band.
        ...(selectedCells.some((cell) => cell.exactRowPastBand) ? { exactPastBand: true as const } : {}),
        ...(cellUnitPastBand ? { cellUnitPastBand: true as const } : {}),
        // A recovered unit taller than the band keeps its hidden overflow
        // (LIBRARY_OVER_PAGE_TABLE_CELL_UNIT_CLIP). A nested table clipped
        // for its authored track makes the row one too, so the body row
        // beside footnotes is clipped again at the band its notes leave.
        ...(!recoversBlockedUnits && (overBandTrack || selectedCells.some((cell) => cell.clipsAuthoredTrack))
          ? { clipsAuthoredTrack: true as const } : {}),
      },
      next: Object.freeze({
        rowIndex: cursor.rowIndex + 1,
        rowFragmentIndex: 0,
        cells: Object.freeze([]),
      }),
      complete: true,
    };
  }
  // Reaching this branch means content genuinely continues from or onto another
  // fragment: a fully retained first fragment returned as a whole row above.
  // A fragment clipped at the band end keeps the height of its content.
  const partHeight = rowPartHeight(source, row, cursor.rowFragmentIndex, clipsRecoveredUnits || boxExceedsBand ? 0 : contentBandPt + verticalInsetsPt);
  // What the minimum adds to a part after the first stands below its content.
  const partFromTop = partHeight.heightRule === 'atLeast' && cursor.rowFragmentIndex > 0;
  const fragmentInput: TableRowLayoutInput = {
    ...fragmentRow,
    id: `${row.id}:fragment:${cursor.rowFragmentIndex}`,
    ...partHeight,
    // `word-layout-in-cell-reference-box` states an overlay from the content
    // top and authored height of a whole cell, which no fragment of a split
    // row has: there the overlay keeps the frames it had before the rule.
    cells: selectedCells.map((cell, index) => {
      const part = recovered(cellInSplitRow(cell.input, `${cell.input.id}:fragment:${cursor.rowFragmentIndex}:${index}`));
      return partFromTop ? { ...part, vAlign: 'top' as const } : part;
    }),
  };
  return {
    selected: {
      wholeSource: false,
      input: fragmentInput,
      logicalRowIndex: row.logicalRowIndex,
      fragmentIndex: cursor.rowFragmentIndex,
      ownership: 'source',
      ranges: selectedCells.map((cell) => cell.range),
      // A recovered unit can still exceed the band; keep it inside the band.
      ...(clipsRecoveredUnits ? { clipAtPageEnd: true } : {}),
      ...(cellUnitPastBand ? { cellUnitPastBand: true as const } : {}),
      ...(boxExceedsBand ? { clipsOverBandBox: true as const } : {}),
      // WORD_OVER_BAND_EXACT_ROW: a nested exact row painted past its band;
      // the row continues on the next page with the unit after it.
      ...(selectedCells.some((cell) => cell.exactRowPastBand) ? { exactPastBand: true as const } : {}),
      ...(!recoversBlockedUnits && selectedCells.some((cell) => cell.clipsAuthoredTrack)
        ? { clipsAuthoredTrack: true as const } : {}),
    },
    next: Object.freeze({
      rowIndex: complete ? cursor.rowIndex + 1 : cursor.rowIndex,
      rowFragmentIndex: complete ? 0 : cursor.rowFragmentIndex + 1,
      cells: complete ? Object.freeze([]) : Object.freeze(selectedCells.map((cell) => cell.next)),
    }),
    complete,
  };
}

/**
 * The fragment of the selected rows, laid out from their inputs alone: the
 * one materialization of a selection. What admission accepted
 * ({@link SelectedRow.input}, and through the nested fragments it holds,
 * every depth below it) is what is laid out, clipped (`clipAtPageEnd`) and
 * painted. The source is read for what is not selected content: column
 * widths, the host cell of a positioned child and that child, which is
 * placed whole. A rotated cell, never sliced, may have its own lines
 * acquired again at the fragment's length ({@link layoutTableFragment}).
 */
function materializeFragment(
  source: RetainedTableAcquisition,
  selected: readonly SelectedRow[],
  context: TableFragmentContext,
): { readonly fragment: TableFragmentLayout; readonly pastBandPt: number } {
  const openers = mergeOpeners(source);
  const fragmentInput: TableLayoutInput = {
    ...source.input,
    id: `${source.input.id}:fragment:${context.page.occurrenceId}`,
    rows: selected.map((row, rowIndex) => {
      // A continuation that opens its merge in this fragment (table.ts
      // gridMergeRole) stands for the cell that opened it in the source: it
      // carries that cell's shading and side rules, at cell and row-exception
      // level, which the content beside the merge was acquired against.
      const above = selected[rowIndex - 1]?.input;
      let cells: TableCellLayoutInput[] | undefined;
      row.input.cells.forEach((cell, cellIndex) => {
        // A row cut across pages gives its cells fragment ids: the merge is
        // found by the cell's place in the source.
        const opener = cell.verticalMerge === 'continue' ? openers.get(mergePlaceKey(row.input, cell)) : undefined;
        if (!opener || continuesMergeFromAbove(above, row.input, cell.columnStart, cell.columnSpan)) return;
        cells ??= [...row.input.cells];
        const { background: _own, ...rest } = cell;
        cells[cellIndex] = {
          ...rest,
          ...(opener.cell.background ? { background: opener.cell.background } : {}),
          borders: { ...cell.borders, left: opener.cell.borders.left, right: opener.cell.borders.right,
            insideV: opener.cell.borders.insideV },
          mergeOpenerExceptionBorders: opener.row.exceptionBorders,
        };
      });
      return cells ? { ...row.input, cells } : row.input;
    }),
  };
  // WORD_REPEATED_HEADER_ROW_FIELD_COPY: a rotated cell acquired again at
  // the fragment's length keeps the fields its row shows.
  const laidOut = layoutTableFragment(
    source, fragmentInput, context.placement, context.services,
    (rowIndex) => {
      const row = selected[rowIndex];
      return row ? repeatedHeaderFieldPage(row.ownership, context, row.input)?.fieldPageIndex : undefined;
    },
  ).layout;
  const rows = laidOut.rows.map((row, rowIndex): TableRowFragmentLayout => {
    const selection = selected[rowIndex]!;
    return Object.freeze({
      ...row,
      logicalRowIndex: selection.logicalRowIndex,
      fragmentIndex: selection.fragmentIndex,
      ownership: selection.ownership,
      occurrenceId: context.page.occurrenceId,
      physicalPageIndex: context.page.physicalPageIndex,
      displayPageNumber: context.page.displayPageNumber,
      cells: Object.freeze(row.cells.map((cell, cellIndex): TableCellFragmentLayout => {
        // The fragment's own layout names the cell that paints a merge
        // whose restart is on an earlier page (table.ts gridMergeRole).
        return Object.freeze({
          ...cell,
          contentRanges: Object.freeze([...(selection.ranges[cellIndex] ?? [])]),
        });
      })),
    });
  });
  const floatingTables = selected.flatMap((selection, rowIndex) => {
    const sourceRow = sourceRowFor(source, selection.logicalRowIndex);
    if (!sourceRow) return [];
    return source.floatingTables.flatMap((occurrence): FloatingTablePlacementLayout[] => {
      const logicalCellIndex = sourceRow.cells.findIndex((cell) => cell.id === occurrence.hostCellId);
      if (logicalCellIndex < 0) return [];
      const ownsAnchorStart = selection.ranges[logicalCellIndex]?.some((range) => (
        range.blockIndex === occurrence.anchorBlockIndex
          && (range.kind === 'whole'
            || (range.kind === 'paragraph' && range.lineStart === 0))
      )) ?? false;
      if (!ownsAnchorStart) return [];

      const selectedCell = selection.input.cells[logicalCellIndex];
      const laidOutCell = rows[rowIndex]?.cells[logicalCellIndex];
      const anchorBlockOffset = selectedCell?.blocks.findIndex((block) => (
        block.sourceBlockIndex === occurrence.anchorBlockIndex
      )) ?? -1;
      const anchorBlock = anchorBlockOffset < 0
        ? undefined : laidOutCell?.blocks[anchorBlockOffset];
      const child = source.nestedById[occurrence.tableId]?.layout;
      if (!laidOutCell || !anchorBlock || !child) {
        throw new Error('Floating table occurrence references missing retained layout data');
      }
      const anchorBounds = Object.freeze({
        xPt: laidOutCell.contentBounds.xPt,
        yPt: laidOutCell.flowBounds.yPt + anchorBlock.offsetPt,
        widthPt: anchorBlock.layout.flowBounds.widthPt,
        heightPt: anchorBlock.layout.flowBounds.heightPt,
      });
      return [Object.freeze({
        kind: 'floating-table-placement' as const,
        occurrenceId: [
          context.page.occurrenceId,
          occurrence.hostCellId,
          occurrence.sourceBlockIndex,
          occurrence.tableId,
        ].join(':'),
        ownership: selection.ownership,
        physicalPageIndex: context.page.physicalPageIndex,
        displayPageNumber: context.page.displayPageNumber,
        ...occurrence,
        ...(occurrence.positioning.widthBasis === 'host-cell-content'
          ? { columnBounds: Object.freeze({ ...laidOutCell.contentBounds }) } : {}),
        anchorBounds,
        child,
      })];
    });
  });
  const resolvedFloatingTables = Object.freeze(selected.flatMap(
    (selection) => selection.resolvedFloatingTables ?? [],
  ));
  const resolvedOccurrenceIds = new Set(
    resolvedFloatingTables.map((placement) => placement.occurrenceId),
  );
  // Column measurement is acquisition-owned. A fragment may rebuild row and
  // border geometry, but must retain the one authoritative width vector.
  // LIBRARY_OVER_PAGE_TABLE_CELL_UNIT_CLIP, library policy (#2443): a
  // fragment in an empty body interval (TableFragmentContext.emptyBodyBand)
  // holds one whole row (takeTableFragment). It is painted whole and
  // unclipped at the interval start with no flow extent, as a body paragraph
  // line there is (body-paginator.ts charges a line no more than the band).
  // A whole row placed past a story-narrowed band is the same fragment and
  // charges that band (WORD_STORY_NARROWED_BAND_ROW_FIRST_UNIT,
  // TableFragmentContext.wholeRowChargePt).
  const emptyBand = context.emptyBodyBand === true;
  const wholeRowChargePt = Math.max(0, context.wholeRowChargePt ?? 0);
  // The one place a fragment's page-local extent is decided, for every way
  // its rows were selected (a cut, a recovered unit, a row admitted whole on
  // its retained track, a cantSplit row, a merge continuation whose track is
  // resolved only here). Selection decides which rows a page takes and may
  // ask for the clip (`clipAtPageEnd`); it cannot leave a fragment past a
  // band no fresh page enlarges, which body admission could never place
  // (body-paginator.ts asks for the same fragment again and does not
  // converge). Such a fragment is clipped at the band end in every context
  // that does not state why it keeps one
  // (TableFragmentContext.keepsOverBandFragment, which lists the callers):
  // library policy, as LIBRARY_OVER_PAGE_TABLE_CELL_UNIT_CLIP. `pastBandPt`
  // reports the extent this clip hides so the caller can still give
  // trailing whole rows back before accepting it.
  const requestedClip = selected.some((row) => row.clipAtPageEnd === true);
  // A cantSplit row placed whole past the band (SelectedRow.wholePastBand,
  // `word-over-page-cant-split-clip`) is the one over-band fragment a
  // selection keeps in a context that otherwise clips: it states its reason
  // to the same predicate.
  // So is a row of exact height placed whole past the band, or one holding
  // such a row (SelectedRow.exactPastBand, `word-over-band-exact-row`).
  // So is a cell unit retained alone past the band, or a row holding one
  // (SelectedRow.cellUnitPastBand, `word-over-band-cell-unit`).
  const paintsPastBand = selected.some((row) => (
    row.wholePastBand === true || row.exactPastBand === true || row.cellUnitPastBand === true
  ));
  const keepsOverBand = context.keepsOverBandFragment
    ?? (paintsPastBand ? 'cant-split-whole-row' : undefined);
  const pastBandPt = !emptyBand && !requestedClip
    && context.availableHeightPt + EPSILON_PT >= context.freshPageHeightPt
    ? tableFragmentPastBandPt(keepsOverBand, laidOut.advancePt, context.availableHeightPt) : 0;
  const clipAtPageEnd = !emptyBand && (requestedClip || pastBandPt > EPSILON_PT);
  const clippedHeightPt = clipAtPageEnd
    ? Math.min(laidOut.advancePt, context.availableHeightPt)
    : laidOut.advancePt;
  // A cantSplit row placed whole past the band: painted whole, and the
  // fragment charges the band it was given, as the whole row of an empty
  // band does below.
  const pastBandHeightPt = !emptyBand && !clipAtPageEnd && paintsPastBand
    && !(context.nestedInUnclippedRow && selected.some((row) => row.cellUnitPastBand === true || row.exactPastBand === true))
    ? Math.min(laidOut.advancePt, Math.max(0, context.availableHeightPt)) : undefined;
  // A row of exact height below repeated header rows is painted past the
  // band from its top for one fresh band (SelectedRow.exactClipPt,
  // WORD_OVER_BAND_EXACT_ROW `clip-from-row-top`).
  const exactClipPt = pastBandHeightPt === undefined ? undefined
    : selected.find((row) => row.exactClipPt !== undefined)?.exactClipPt;
  const exactClipBounds = exactClipPt !== undefined && laidOut.advancePt > exactClipPt + EPSILON_PT
    ? Object.freeze({ ...laidOut.flowBounds, heightPt: exactClipPt }) : undefined;
  const flowBounds = clipAtPageEnd
    ? { ...laidOut.flowBounds, heightPt: clippedHeightPt }
    : laidOut.flowBounds;
  // The page-end clip cuts only what overflows the page bottom. Content,
  // fills and cell-anchored drawings keep the flow-box clip; the fragment's
  // own border pass gets the laid-out ink horizontally and above the
  // fragment, because materializeBorders (layout/table.ts) retains side
  // strokes centred on the table edge and the flow-box clip would halve them.
  // Hidden overflow takes further pages only for a recovered unit taller
  // than the band (the rows that asked for the clip), and not when:
  // - the clip is of an authored track past every band, as at a
  //   story-narrowed page start (takeTableFragment; #2495);
  // - the row's own box exceeds the band: each fragment of the row repeats
  //   that box and would count the same hidden extent out again on every
  //   page;
  // - no row asked: nothing of the selection continues from the hidden part.
  // The box is read through tableFragmentPastBandPt, as every over-band
  // extent of this policy is: a context that keeps an over-band fragment
  // charges what it charged before.
  // Library policy (LIBRARY_OVER_PAGE_TABLE_CELL_UNIT_CLIP).
  // - the selection fragmented the row as a cantSplit row without the
  //   property (SelectedRow.splitsCantSplitRow, `word-over-page-cant-split-clip`,
  //   mode 15), not one that kept the clip: measured, each unit that
  //   runs past the band is followed by the next one on the next page.
  //   Measured on bands as tall as a fresh page's; a band taller than the
  //   one a fresh page would offer (its notes reserve more there) is
  //   unmeasured and charges as before.
  const chargesHiddenOverflow = requestedClip && !selected.some((row) => (
    row.clipsAuthoredTrack === true || row.clipsOverBandBox === true
      || (row.splitsCantSplitRow === true
        && context.availableHeightPt <= context.freshPageHeightPt + EPSILON_PT)
      || (row.clipAtPageEnd === true && tableFragmentPastBandPt(
        keepsOverBand, rowMarginsPt(row.input), context.availableHeightPt,
      ) > EPSILON_PT)
  ));
  const rawFragment: TableFragmentLayout = {
    ...laidOut,
    flowBounds,
    ...(emptyBand ? {
      flowBounds: Object.freeze({
        ...laidOut.flowBounds,
        heightPt: Math.max(0, Math.min(laidOut.flowBounds.heightPt, wholeRowChargePt)),
      }),
      advancePt: wholeRowChargePt,
    } : {}),
    ...(pastBandHeightPt !== undefined ? {
      flowBounds: Object.freeze({ ...laidOut.flowBounds, heightPt: pastBandHeightPt }),
      advancePt: pastBandHeightPt,
      // What lies past the band still counts one continuation page before
      // an authored page break (body-paginator.ts,
      // word-over-page-cell-break-occupancy), and no more than that one: the
      // rows and paragraphs after the row start on the next page however
      // far the row runs past the band (word-over-page-cant-split-clip).
      unpaintedOverflowPt: Math.max(0, Math.min(laidOut.advancePt - pastBandHeightPt, context.freshPageHeightPt)),
    } : {}),
    ...(exactClipBounds ? {
      inkBounds: exactClipBounds,
      clipBounds: exactClipBounds,
      borderClipBounds: pageEndClipBounds(laidOut.inkBounds, exactClipBounds),
    } : {}),
    ...(clipAtPageEnd ? {
      unpaintedOverflowPt: chargesHiddenOverflow ? Math.max(0, laidOut.advancePt - clippedHeightPt) : 0,
      inkBounds: flowBounds,
      clipBounds: flowBounds,
      borderClipBounds: pageEndClipBounds(laidOut.inkBounds, flowBounds),
      advancePt: clippedHeightPt,
    } : {}),
    columnWidthsPt: source.layout.columnWidthsPt,
    rows: Object.freeze(rows),
    floatingTables: Object.freeze(floatingTables.filter(
      (placement) => !resolvedOccurrenceIds.has(placement.occurrenceId),
    )),
    resolvedFloatingTables,
    ...(context.floatingTableRegistry ? {
      resolvedFloatingTableCoordinateSpace: context.floatingTableRegistry.coordinateSpace,
    } : {}),
  };
  // Seal the fragment as a processed root when it is built from engine-built
  // tables only (hasEngineProvenance) and carries no floating-table aliases,
  // so body occurrence projection shares its payload via `ownedProjectionOf`
  // instead of deep-cloning every row and paragraph. Any other fragment
  // keeps the shallow freeze (preserving every inner freeze and never
  // mutating or trusting caller-owned registry/occurrence objects).
  const canSeal = hasEngineProvenance(source.layout)
    && hasEngineProvenance(laidOut)
    && floatingTables.length === 0
    && resolvedFloatingTables.length === 0;
  const fragment: TableFragmentLayout = canSeal
    ? (sealEngineDerivedPlainData(
        rawFragment, 'TableFragmentLayout', [source.layout, laidOut], false,
      ) as TableFragmentLayout)
    : Object.freeze(rawFragment);
  return { fragment, pastBandPt };
}

/** Border ink bounds cut at the bottom of the page-end-clipped flow box only. */
export function pageEndClipBounds(ink: LayoutRect, flow: LayoutRect): LayoutRect {
  const xPt = Math.min(ink.xPt, flow.xPt);
  const yPt = Math.min(ink.yPt, flow.yPt);
  const rightPt = Math.max(ink.xPt + ink.widthPt, flow.xPt + flow.widthPt);
  return { xPt, yPt, widthPt: rightPt - xPt, heightPt: flow.yPt + flow.heightPt - yPt };
}

/** How a selection pass prepares the row at one fragment position
 * ({@link takeTableFragment}): `final`, the track a previous pass's
 * materialization gave that position (absent before one did), and `seed`,
 * the row placed there in that pass. `used` is told every track the row's
 * preparation reads, the last being the accepted one's. */
type FragmentRowFrame = Readonly<{
  final?: (candidate: TableRowLayoutInput) => TableRowLayout;
  seed?: TableRowLayoutInput;
  used: (row: TableRowLayout) => void;
}>;

/** What the latest materialization holding a fragment position left for the
 * next selection pass: its track there, and what that pass placed and
 * resolved there (seeds only). */
type FragmentPositionHint = Readonly<{
  final: (candidate: TableRowLayoutInput) => TableRowLayout;
  placed?: TableRowLayoutInput;
  cut?: TableRowLayoutInput;
  resolved: readonly ResolvedFloatingTablePlacementLayout[];
}>;

type FragmentPass = Readonly<{
  result: TableFragmentResult;
  /** The rows the result's fragment materializes, in position order. */
  selected: readonly SelectedRow[];
  /** Per position, the key of the track its preparation was accepted in. */
  used: ReadonlyMap<number, string>;
  placed: ReadonlyMap<number, TableRowLayoutInput>;
  cut: ReadonlyMap<number, TableRowLayoutInput>;
}>;

/** Answers of a pass whose repeated header rows alone exceed every band of
 * the section, or a band no fresh page enlarges (takeTableFragmentPass), so
 * that asking for a fresh page cannot repeat them. */
const repeatedHeadersExceedFreshBand = new WeakSet<TableFragmentResult>();

/** Default budget for one table geometry convergence. */
const TABLE_CONVERGENCE_PASS_LIMIT = 16;

/**
 * The next fragment of a paginated table (library policy for the rows'
 * page-placed content, below).
 *
 * A row whose content is placed by its geometry — page-placed content below
 * its cells (rowPagePlacement) and its own §17.4.57 positioned children
 * (finalFrameRow) — is prepared before the fragment holding it is laid out,
 * so a selection pass reads its track from an estimate: the rows selected
 * above it (probeFragmentRow), or the row by itself below them. Neither is the
 * materialized fragment's track when a merge continues below the row (the
 * merge's deficit then lands lower, not on the row) or when the rows below
 * change its rule footprint, and a centered or bottom-aligned cell's content,
 * every anchor in it and so every wrap, sits where its track puts it.
 *
 * So the fragment is solved to an exact fixed point: a pass selects and
 * materializes the fragment as before; if every row prepared against a track
 * was accepted in the very track the materialization gives it (equal
 * {@link rowTrackKey}), the pass is the result. Otherwise the next pass is
 * run from scratch — page admission, repeated headers, cut reselection and
 * the ownership of continuations included — with each position prepared in
 * the latest materialization's track of it (table.ts laidOutTableTracks) and
 * seeded by what was placed there. Admission therefore uses the heights of
 * rows prepared in their final tracks, and the result's registry delta and
 * placements are its own pass's (an earlier pass leaves nothing). No
 * threshold is applied; exhaustion fails closed.
 *
 * Cost: a table without such rows takes one pass, unchanged. Otherwise a
 * pass is the selection (proportional to the selected rows, with the prefix
 * probes) plus one frame build proportional to the fragment; passes are
 * bounded by the guard, and every pass after the first is charged to the
 * session's acquisition budget (runtime-state.ts), as a speculative whole
 * layout nested in another is, since a nested table's fragments are solved
 * inside its parent's passes.
 */
export function takeTableFragment(
  acquired: RetainedTableAcquisition,
  cursor: TableFragmentCursor,
  context: TableFragmentContext,
): TableFragmentResult {
  const source = cursor.mergedCells ? carriedMergeSource(acquired, cursor, context) : acquired;
  // WORD_REPEATED_HEADER_ROW_FIELD_COPY: each header row repeated on this
  // page shows the fields of the page of its own first occurrence, and the
  // continuation of a placed fragment records the header rows first placed
  // here.
  const copies = context.repeatedHeaderRowFields === 'first-occurrence';
  // Read only where a repeated header row is prepared.
  const fieldPages = copies ? cursor.headerPages : undefined;
  const result = withCarriedMerges(cursor, takeKeptTableFragment(
    source,
    cursor,
    context.repeatedHeaderFieldPages === fieldPages ? context : Object.freeze({ ...context, repeatedHeaderFieldPages: fieldPages }),
  ));
  const next = result.nextCursor;
  if (!copies || result.fragment === null || next === null) return result;
  const carried = withRepeatedHeaderPages(source.input, cursor, context.page.physicalPageIndex, next);
  return carried === next ? result : Object.freeze({ ...result, nextCursor: carried });
}

/** WORD_REPEATED_HEADER_ROW_FIELD_COPY: `next`, the continuation of a
 * fragment of `table` taken at `from` on `physicalPageIndex`, carrying the
 * first page of each leading header row (TableFragmentCursor.headerPages):
 * those `from` records, and one record of this page for the leading header
 * rows whose first occurrence starts in the fragment (from `from` up to
 * `next`, the row `next` continues included). A table without header rows
 * carries none. Also called where a caller moves a cursor between
 * acquisitions of one table (body-table-measurement.ts owner segments), with
 * `table`, `from` and `next` in the source table's rows.
 *
 * Work: the rows of the fragment only. Whether they are leading header rows
 * is read from them and from the history (the row before the fragment ends
 * the last record, or the fragment starts at the table's first row), never
 * by counting the table's header rows: an acquisition that depends on its
 * page is a new input on every page, which no per-input cache would serve. */
export function withRepeatedHeaderPages(
  table: TableLayoutInput,
  from: TableFragmentCursor,
  physicalPageIndex: number,
  next: TableFragmentCursor,
): TableFragmentCursor {
  // The first row whose first occurrence starts in this fragment: a row
  // `from` continues started on an earlier page.
  const firstRow = from.rowIndex + (from.rowFragmentIndex > 0 ? 1 : 0);
  const placedEnd = Math.min(table.rows.length, next.rowIndex + (next.rowFragmentIndex > 0 ? 1 : 0));
  let headerPages = from.headerPages;
  const first = table.rows[firstRow];
  const continuesLeadingRows = firstRow === 0
    ? first?.logicalRowIndex === 0
    : headerPages?.toLogicalRowIndex === table.rows[firstRow - 1]!.logicalRowIndex + 1;
  let endRow = firstRow;
  if (continuesLeadingRows) {
    while (endRow < placedEnd && table.rows[endRow]!.repeatedHeader === true) endRow += 1;
  }
  if (endRow > firstRow) {
    const record: HeaderRowPages = Object.freeze({
      fromLogicalRowIndex: first!.logicalRowIndex,
      toLogicalRowIndex: table.rows[endRow - 1]!.logicalRowIndex + 1,
      physicalPageIndex,
    });
    if (headerPages) headerRowPagesBefore.set(record, headerPages);
    headerPages = record;
  }
  if (headerPages === undefined || next.headerPages === headerPages) return next;
  return Object.freeze({ ...next, headerPages });
}

/** WORD_KEEP_NEXT_ROW. Rows that refer to a footnote are not measured: their
 * page is decided with the note. */
export function rowKeptWithNext(source: RetainedTableAcquisition, index: number): boolean {
  const row = source.input.rows[index];
  return row?.keepNext === true && !rowRefersToFootnote(source, row);
}

/** The first of the rows kept together that end with row `last`. */
export function keptRowsStart(source: RetainedTableAcquisition, from: number, last: number): number {
  let start = last;
  while (start > from && rowKeptWithNext(source, start - 1)) start -= 1;
  return start;
}

/** WORD_KEEP_NEXT_ROW: a page that ends within rows kept with the next one, or
 * between them and that one, ends above the first of them. Rows that start a
 * page stay on it. */
function takeKeptTableFragment(
  source: RetainedTableAcquisition,
  cursor: TableFragmentCursor,
  context: TableFragmentContext,
): TableFragmentResult {
  const result = takeTableFragmentOnPage(source, cursor, context);
  const next = result.nextCursor;
  if (!context.keepNextRows || !result.fragment || !next) return result;
  const last = next.rowFragmentIndex > 0 ? next.rowIndex : next.rowIndex - 1;
  if (last < cursor.rowIndex || !rowKeptWithNext(source, last)) return result;
  const start = keptRowsStart(source, cursor.rowIndex, last);
  let keptPt = 0;
  for (let index = start; context.keepNextRows.leavesPage && keptPt <= context.freshPageHeightPt + EPSILON_PT; index += 1) {
    keptPt += source.layout.rows[index]?.advancePt ?? 0;
    if (!rowKeptWithNext(source, index)) break;
  }
  const leaves = keptPt > context.freshPageHeightPt + EPSILON_PT ? { keptRowsLeavePage: true as const } : {};
  if (start > cursor.rowIndex) {
    return Object.freeze({
      ...takeTableFragmentOnPage(source, cursor, Object.freeze({ ...context, breakBeforeRowIndex: start })), ...leaves,
    });
  }
  return cursor.rowIndex === 0 && cursor.rowFragmentIndex === 0 && context.keepNextRows.movesTable
    && context.availableHeightPt + EPSILON_PT < context.freshPageHeightPt
    ? Object.freeze({ fragment: null, nextCursor: cursor, requiresFreshPage: true, ...leaves })
    : Object.freeze({ ...result, ...leaves });
}

/** Whether the first header rows of the table end this page, another row
 * comes next, and a fresh page has more room for both. */
function holdsOnlyHeaderRows(
  source: RetainedTableAcquisition,
  cursor: TableFragmentCursor,
  { fragment, nextCursor }: TableFragmentResult,
  context: TableFragmentContext,
): boolean {
  const { rows } = source.input;
  return fragment !== null && nextCursor !== null
    && context.availableHeightPt + EPSILON_PT < context.freshPageHeightPt
    && cursor.rowIndex === 0 && cursor.rowFragmentIndex === 0
    && nextCursor.rowIndex > 0 && nextCursor.rowFragmentIndex === 0
    && rows.slice(0, nextCursor.rowIndex).every((row) => row.repeatedHeader);
}

function takeTableFragmentOnPage(
  source: RetainedTableAcquisition,
  cursor: TableFragmentCursor,
  context: TableFragmentContext,
): TableFragmentResult {
  if (context.emptyBodyBand === true) {
    const { clipsNestedOverBandTrack: _ordinaryPagesOnly, ...rowContext } = context;
    // #2505: a continued cantSplit row below a covering header takes
    // one line, not its entire remainder. Recover at zero capacity even
    // when the next page's stories have not yet been measured.
    // Footnoted rows keep whole-row recovery so note admission can converge.
    const row = source.input.rows[cursor.rowIndex];
    if (cursor.rowFragmentIndex > 0 && context.overBandCellUnit === 'unclipped'
      && row?.cantSplit && !rowRefersToFootnote(source, row)) {
      return takeTableFragmentPasses(source, cursor, { ...rowContext, freshPageHeightPt: 0 });
    }
    return takeTableFragmentPasses(source, cursor, emptyBodyBandRowContext(source, cursor, rowContext));
  }
  if (context.narrowedBodyBand === undefined) {
    const decides = context.repeatedHeaderRowAdmission === 'next-unit' && context.compatibility === 'word';
    const result = takeTableFragmentPasses(source, cursor, context);
    // Mode 15 leaves no repeated header rows alone at the end of a page.
    if (decides && holdsOnlyHeaderRows(source, cursor, result, context)) {
      const { minimumRowExtentPt } = result;
      return Object.freeze({ fragment: null, nextCursor: cursor, requiresFreshPage: true,
        ...(minimumRowExtentPt === undefined ? {} : { minimumRowExtentPt }) });
    }
    // §17.4.49 repeats the header rows at the top of each page, which header
    // rows taller than every band of the section cannot be: every page would
    // ask for the next one and the table would never progress (#2495). They
    // are then not repeated, as at a story-narrowed page start whose band
    // never holds them (WORD_STORY_NARROWED_BAND_ROW_FIRST_UNIT; library
    // policy on other pages). Their first occurrence is an ordinary source
    // row. Header rows that may fit some page (leadingHeaderLeastHeightOf)
    // ask for a fresh page only while it offers a taller band than this one,
    // the rule the source rows follow (canGainPageSpace); otherwise they are
    // left out of this fragment alone, whatever their content (an auto row)
    // or the stories of the page, so every page places a source unit and
    // the pagination ends (#2501).
    // So are header rows that crowd out the source content below them on a
    // band no fresh page enlarges (headersCrowdOutSource): kept, they would
    // leave it clipped, or consumed unpainted, as a story-narrowed page start
    // leaves them out (sourceRowPastClip), or charge more than the band.
    // They are left out only where that helps: the fragment without them
    // shows the content, and admission can place it (a floating table
    // admits an over-band row intact; an exact cell clips its own content).
    const withoutHeaders = () => takeTableFragmentPasses(source, cursor, Object.freeze({
      ...context, omitsRepeatedHeaders: true as const,
    }));
    if (repeatedHeadersExceedFreshBand.has(result)) return withoutHeaders();
    // WORD_REPEATED_HEADER_ROW_ADMISSION: all or nothing, by the next unit:
    // one fragment with the header rows, and at most one without.
    if (decides && repeatedHeadersLeaveNextUnitOut(source, cursor, result, context)) {
      const retried = withoutHeaders();
      if (retried.fragment === null) return result;
      // WORD_OVER_BAND_EXACT_ROW: in mode 15 a table that ends on a page
      // whose header rows were left out above an exact row ends that page.
      // Measured for this admission in general; applied here only where the
      // exact row left them out, the other admissions keep the boundary
      // they had.
      return result.exactRowPastBand === true && retried.nextCursor === null
        ? Object.freeze({ ...retried, endsPageWithoutHeaderRows: true as const })
        : retried;
    }
    if (!headersCrowdOutSource(result, context)) return result;
    const retried = withoutHeaders();
    return sourceCrowded(retried, context) ? result : retried;
  }
  // WORD_OVER_BAND_EXACT_ROW and WORD_OVER_BAND_CELL_UNIT are not applied
  // at such a page start (only before mode 15,
  // storyNarrowedBandRowFirstUnit): the whole-row rule there decides as
  // before.
  const {
    overBandExactRow: _ordinaryPageStartsOnly, overBandCellUnit: _ordinaryBandsOnly, ...pageStartContext
  } = context;
  const taken = takeStoryNarrowedPageStartFragment(source, cursor, pageStartContext);
  // At such a page start the overflow of a row past the band takes no
  // further page (Word controls, measured for whole rows). The fragment
  // that keeps the page-end clip for its footnotes charges none either: on
  // a band of a few points the hidden extent of one row would otherwise be
  // counted out in dozens of pages.
  return context.narrowedBodyBand === 'clipped' && taken.fragment?.unpaintedOverflowPt
    ? Object.freeze({ ...taken, fragment: Object.freeze({ ...taken.fragment, unpaintedOverflowPt: 0 }) })
    : taken;
}

function takeStoryNarrowedPageStartFragment(
  source: RetainedTableAcquisition,
  cursor: TableFragmentCursor,
  context: TableFragmentContext,
): TableFragmentResult {
  // Rows the band does not hold are decided by the whole-row rule below,
  // nested tables included: they keep their whole tracks here.
  const { narrowedBodyBand: pageStart, clipsNestedOverBandTrack: _ordinaryPagesOnly, repeatedHeaderRowAdmission: _ordinaryHeadersOnly, ...plainContext } = context;
  // Without the page-end clip, the trial is read as it is selected: whether
  // the band holds it decides the whole-row answer below
  // (TableFragmentContext.keepsOverBandFragment).
  const ordinaryContext: TableFragmentContext = pageStart === 'clipped'
    ? Object.freeze({ ...plainContext, clipsOverBandTrack: true as const })
    : Object.freeze({ ...plainContext, keepsOverBandFragment: 'story-narrowed-whole-row' as const });
  const ordinary = takeTableFragmentPasses(source, cursor, ordinaryContext);
  // WORD_STORY_NARROWED_BAND_ROW_FIRST_UNIT, the whole rule. The ordinary
  // pagination stands wherever it places something the band holds: rows
  // that fit, a row split at a line the band holds, their repeated header
  // rows. A following page with a taller band also keeps it (the table moves
  // there). Otherwise the band does not hold the first unit below the
  // repeated header rows: the ordinary answer is a fragment clipped at the
  // band end (LIBRARY_OVER_PAGE_TABLE_CELL_UNIT_CLIP,
  // word-over-page-cant-split-clip) or, when not even the header rows fit,
  // a request for a fresh page that every page would repeat. The header
  // rows are then not repeated (Word control), and the same question is
  // asked without them. A band that still does not hold the first unit
  // gets the whole row, of any height and line count, alone: the
  // empty-interval fragment (emptyBodyBandRowContext), charging the band
  // and ending the page. It always holds its row, so every answer advances
  // the table and the pagination ends.
  const bandPt = context.availableHeightPt;
  if (bandPt + EPSILON_PT < context.freshPageHeightPt) return ordinary;
  const held = (result: TableFragmentResult) => result.fragment !== null && !result.requiresFreshPage
    && result.fragment.clipBounds === undefined
    && result.fragment.advancePt <= bandPt + EPSILON_PT;
  if (held(ordinary)) return ordinary;
  const withoutHeaders = leadingHeaderCountOf(source.input) > 0
    ? takeTableFragmentPasses(source, cursor, Object.freeze({
      ...ordinaryContext, omitsRepeatedHeaders: true as const,
    }))
    : null;
  // A fragment that keeps the page-end clip (its footnotes lie below the
  // band) is the ordinary one. The repeated header rows stay left out, as
  // in the whole-row answer this one replaces, where no page can show the
  // row below them: the ordinary pass selects nothing (the band does not
  // hold the header rows), or its first source row starts at or below the
  // clip, consumed without being painted while its footnotes are shown.
  if (pageStart === 'clipped') {
    // The first source content, not only its row, is read (#2501): a cell
    // margin can put the line of a row that starts inside the clip past it.
    return withoutHeaders && (ordinary.fragment === null || sourceRowPastClip(ordinary)
      || (ordinary.fragment.rows[0]?.ownership === 'repeated-header' && firstSourceContentPastClip(ordinary)
        && !firstSourceContentPastClip(withoutHeaders)))
      ? withoutHeaders : ordinary;
  }
  if (withoutHeaders && held(withoutHeaders)) return withoutHeaders;
  const whole = takeTableFragmentPasses(source, cursor, emptyBodyBandRowContext(source, cursor, Object.freeze({
    ...ordinaryContext,
    emptyBodyBand: true as const,
    wholeRowChargePt: Math.max(0, bandPt),
  })));
  return whole.fragment === null ? whole : Object.freeze({ ...whole, placedWholePastBand: true as const });
}

/** Whether the first source row of a fragment clipped at the band end
 * starts at or below that end (below its repeated header rows): it would be
 * consumed without being painted. */
function sourceRowPastClip(result: TableFragmentResult): boolean {
  const clip = result.fragment?.clipBounds;
  const firstSourceRow = result.fragment?.rows.find((row) => row.ownership === 'source');
  return clip !== undefined && firstSourceRow !== undefined
    && firstSourceRow.flowBounds.yPt + EPSILON_PT >= clip.yPt + clip.heightPt;
}

/** Whether a line paints something: a placement other than text and tabs,
 * or text that is not only white space. A blank line, such as the empty
 * paragraph of an empty cell, is no content to keep header rows from. */
function lineHasInk(line: ParagraphLayout['lines'][number]): boolean {
  return line.placements.some((placement) => placement.kind === 'text'
    ? placement.text.trim().length > 0
    : placement.kind !== 'tab');
}

/** Where the first content of the first source row of a table (below its
 * repeated header rows) starts against the clip end: `past` when some cell
 * has its first content wholly at or past it, so that it is never painted.
 * A cell's first content is the first inked line (lineHasInk) of its first
 * paragraph that has one (a hidden or blank paragraph has none), or the same content of a nested
 * table, under the nearer of that table's own clip and the clips around it;
 * rotated text, the top of its content box mapped into the table.
 * `dyPt` places the table's coordinates in those of `clipEndPt`, as
 * canvas-table.ts paints it. */
function firstSourceContentAgainstClip(
  table: TableLayout,
  dyPt: number,
  clipEndPt: number,
): 'past' | 'inside' | 'none' {
  const endPt = table.clipBounds === undefined
    ? clipEndPt : Math.min(clipEndPt, dyPt + table.clipBounds.yPt + table.clipBounds.heightPt);
  // A fragment row states its occurrence; a source layout only marks header
  // rows, whose first occurrence is the table's own.
  const row = table.rows.find((candidate) => {
    const ownership = (candidate as Partial<TableRowFragmentLayout>).ownership;
    return ownership === undefined ? candidate.repeatedHeader !== true : ownership === 'source';
  });
  if (!row) return 'none';
  let inside = false;
  for (const cell of row.cells) {
    if (cell.verticalMerge === 'continue' && cell.visualMergeOwnership !== 'continuation') continue;
    let state: 'past' | 'inside' | 'none' = 'none';
    // An exact-height cell clips its own content (canvas-table.ts).
    const cellEndPt = cell.clipBounds === undefined || cell.verticalText
      ? endPt : Math.min(endPt, dyPt + cell.clipBounds.yPt + cell.clipBounds.heightPt);
    // Rotated text (§17.4.72) is laid out in a local frame that its
    // transform maps into the table, as canvas-table.ts paints it: its
    // content box starts at the least table y of that box's corners.
    if (cell.verticalText) {
      if (!cell.blocks.some((block) => block.layout.kind === 'table' || block.layout.lines.some(lineHasInk))) continue;
      const m = cell.verticalText.transform;
      const box = cell.contentBounds;
      const topPt = Math.min(...[box.xPt, box.xPt + box.widthPt].flatMap((xPt) => (
        [box.yPt, box.yPt + box.heightPt].map((yPt) => m.b * xPt + m.d * yPt + m.f)
      )));
      state = dyPt + topPt + EPSILON_PT >= endPt ? 'past' : 'inside';
    }
    for (const block of cell.verticalText ? [] : cell.blocks) {
      const blockDyPt = dyPt + cell.flowBounds.yPt + block.offsetPt;
      if (block.layout.kind === 'table') {
        state = firstSourceContentAgainstClip(block.layout, blockDyPt, cellEndPt);
      } else {
        const line = block.layout.lines.find(lineHasInk);
        if (line !== undefined) {
          state = blockDyPt - block.layout.flowBounds.yPt + line.bounds.yPt + EPSILON_PT >= cellEndPt ? 'past' : 'inside';
        }
      }
      if (state !== 'none') break;
    }
    if (state === 'past') return 'past';
    if (state === 'inside') inside = true;
  }
  return inside ? 'inside' : 'none';
}

/** Whether the first source content of a fragment would be consumed without
 * being painted (firstSourceContentAgainstClip). */
function firstSourceContentPastClip(result: TableFragmentResult): boolean {
  return result.fragment !== null
    && firstSourceContentAgainstClip(result.fragment, 0, Number.POSITIVE_INFINITY) === 'past';
}

/** Whether the repeated header rows heading a fragment, on a band the next
 * page does not enlarge, crowd out the source content below them: the
 * content selected against the space they leave, as on a fresh band
 * (LIBRARY_OVER_PAGE_TABLE_CELL_UNIT_CLIP), starts at or past the clip
 * end in some cell, at any nesting depth, and would be consumed without
 * being painted (firstSourceContentPastClip), or the fragment advances past
 * the band (its own margins need more) and admission can never place it.
 * Header rows above content they leave partly painted (a unit taller than
 * the space below them, clipped) are kept, as before. Never true for a
 * fragment without repeated header rows. */
/** WORD_REPEATED_HEADER_ROW_ADMISSION (`next-unit`): whether the fragment
 * selected with repeated header rows, on a band the next page does not
 * enlarge, leaves the next unit of the table short below them: the first
 * source row is clipped at the band end or exceeds the band, or it is a
 * cantSplit row whose rest the fragment does not complete, or a row of
 * exact height (at any depth) is placed past the band below them
 * (WORD_OVER_BAND_EXACT_ROW). An exact row the latter rule does not govern
 * is decided as before (headersCrowdOutSource). */
function repeatedHeadersLeaveNextUnitOut(
  source: RetainedTableAcquisition,
  cursor: TableFragmentCursor,
  result: TableFragmentResult,
  context: TableFragmentContext,
): boolean {
  const fragment = result.fragment;
  if (!fragment) return false;
  if (context.availableHeightPt + EPSILON_PT < context.freshPageHeightPt) return false;
  // Without repeated header rows there is nothing to leave out.
  if ((fragment.rows[0] as Partial<TableRowFragmentLayout> | undefined)?.ownership !== 'repeated-header') return false;
  // WORD_OVER_BAND_EXACT_ROW: a row of exact height, at any depth, is a
  // unit of its exact height. One placed past the band is the first unit
  // below the header rows (takeTableFragmentPass places it only there), and
  // it does not fit below them. It refers to no footnote (that row keeps
  // the earlier path in every mode, wordOverBandExactRow).
  if (result.exactRowPastBand === true) return true;
  // WORD_OVER_BAND_CELL_UNIT: so is a cell unit retained alone and painted
  // past the band below them.
  if (result.cellUnitPastBand === true) return true;
  // Any other exact row (one the rule does not govern) is decided as before.
  if (source.input.rows[cursor.rowIndex]?.heightRule === 'exact') return false;
  // The extent the next unit needs, not the one a clip leaves it.
  if (!nextUnitLeftOut(
    source, cursor, result.nextCursor, fragment,
    fragment.clipBounds !== undefined || fragment.advancePt > context.availableHeightPt + EPSILON_PT,
  )) return false;
  // A fragment that refers to footnotes is unmeasured and decided as before.
  return footnoteIdsInRetainedSlice(fragment).length === 0;
}

/** Whether a next unit of `table`, the fragment taken from `start`, is left
 * out: the rest of the row at `start` when it is a cantSplit row, else the
 * units its cells continue with, each the next unit of a table nested
 * there, at any depth (measured: nested rows are units). A unit is left out
 * when its cantSplit row is unfinished, or when its nested fragment is
 * clipped in its own band inside a row that reports no clip of its own
 * (`clipped`, for the outermost fragment). An exact row is outside this
 * test at every depth: one placed past its band is read from the fragment
 * result (repeatedHeadersLeaveNextUnitOut), any other is unmeasured. */
function nextUnitLeftOut(
  source: RetainedTableAcquisition,
  start: TableFragmentCursor,
  next: TableFragmentCursor | null,
  table: TableLayout,
  clipped: boolean,
): boolean {
  const row = source.input.rows[start.rowIndex];
  if (!row || row.heightRule === 'exact') return false;
  const continues = next !== null && next.rowIndex === start.rowIndex;
  if (clipped || (row.cantSplit === true && continues)) return true;
  const rowLayout = table.rows.find((candidate) => (
    (candidate as Partial<TableRowFragmentLayout>).ownership !== 'repeated-header'
  ));
  return row.cells.some((cell, index) => {
    const cellStart = start.cells[index] ?? emptyCellCursor();
    const block = nextFlowBlockAt(cell, cellStart);
    const nested = block && source.nestedById[block.layout.id];
    const nestedLayout = nested
      && rowLayout?.cells[index]?.blocks.find((candidate) => candidate.layout.kind === 'table')?.layout;
    if (!nested || nestedLayout?.kind !== 'table') return false;
    const cellNext = continues ? next.cells[index] : undefined;
    const nestedNext = cellNext && cellNext.nestedCursor !== null && nextFlowBlockAt(cell, cellNext) === block
      ? cellNext.nestedCursor : null;
    return nextUnitLeftOut(
      nested, cellStart.nestedCursor ?? startTableFragmentCursor(), nestedNext, nestedLayout,
      nestedLayout.clipBounds !== undefined,
    );
  });
}

/** Whether the row can be fragmented unit by unit: a cell of its own starts
 * with a unit (a paragraph line or a nested table) that a cell cursor can
 * pass, and so does every row of every table nested in it. A row without
 * cells, or whose cells own no flow or only continue a vertical merge, has
 * none. Decided once for each row input, so a chain of nested rows is
 * scanned once however many of its levels ask; `chargeScan` counts the rows
 * decided. */
export function tableRowHasSelectableUnits(
  source: Pick<RetainedTableAcquisition, 'nestedById'>,
  row: TableRowLayoutInput,
  chargeScan?: (units: number) => void,
): boolean {
  const known = rowsWithSelectableUnits.get(row);
  if (known !== undefined) return known;
  chargeScan?.(1);
  const result = row.cells.some((cell) => cell.verticalMerge !== 'continue'
    && nextFlowBlockAt(cell, emptyCellCursor()) !== undefined)
    && row.cells.every((cell) => cell.blocks.every((block) => {
      const nested = source.nestedById[block.layout.id];
      return !nested
        || nested.input.rows.every((nestedRow) => tableRowHasSelectableUnits(nested, nestedRow, chargeScan));
    }));
  rowsWithSelectableUnits.set(row, result);
  return result;
}
const rowsWithSelectableUnits = new WeakMap<TableRowLayoutInput, boolean>();

/** Whether the content of a row, the tables nested in it at any depth
 * included, refers to a footnote (WORD_OVER_BAND_EXACT_ROW). Decided once
 * for each row input. */
function rowRefersToFootnote(source: RetainedTableAcquisition, row: TableRowLayoutInput): boolean {
  const known = rowsReferringToFootnotes.get(row);
  if (known !== undefined) return known;
  // A cell's content is its blocks and the §17.4.57 positioned tables it
  // hosts, which acquisition keeps apart from the blocks
  // (RetainedTableAcquisition.floatingTables, indexed by host cell, read
  // once per row). TableCellLayoutInput holds no other content: rotated
  // text (§17.4.72) is laid out from the same blocks, and a recovered
  // fragment's cells are cut from them. What a block holds outside its
  // lines (a paragraph's text boxes and drawings, a table's nested and
  // positioned tables, at any depth) is read by refersToFootnote and
  // acquisitionRefersToFootnote.
  const { byHostCell } = floatingTableIndexOf(source);
  const result = row.cells.some((cell) => cell.blocks.some((block) => {
    const nested = source.nestedById[block.layout.id];
    return nested ? acquisitionRefersToFootnote(nested) : refersToFootnote(block.layout);
  }) || (byHostCell.get(cell.id) ?? []).some((index) => {
    const hosted = source.nestedById[source.floatingTables[index]!.tableId];
    return hosted !== undefined && acquisitionRefersToFootnote(hosted);
  }));
  rowsReferringToFootnotes.set(row, result);
  return result;
}
const rowsReferringToFootnotes = new WeakMap<TableRowLayoutInput, boolean>();

/** Whether a retained table refers to a footnote at any depth: its layout
 * and every table it holds, in flow or positioned (nestedById holds both),
 * with their own. Kept per acquisition. */
function acquisitionRefersToFootnote(source: RetainedTableAcquisition): boolean {
  const known = acquisitionsReferringToFootnotes.get(source);
  if (known !== undefined) return known;
  const result = refersToFootnote(source.layout)
    || Object.values(source.nestedById).some(acquisitionRefersToFootnote);
  acquisitionsReferringToFootnotes.set(source, result);
  return result;
}
const acquisitionsReferringToFootnotes = new WeakMap<RetainedTableAcquisition, boolean>();

/** The context everything `row` holds is taken in, on every page of the
 * row. A row of any height whose content, at any depth, refers to a
 * footnote is outside WORD_OVER_BAND_EXACT_ROW (wordOverBandExactRow) and
 * WORD_OVER_BAND_CELL_UNIT, and so is all it holds: every cell and nested
 * table, at any depth, is taken without the rules, as before them, so the
 * outermost row that holds a reference decides for every exact row and
 * over-band unit beside it. The answer is the row's cached one (nested
 * tables' answers are cached as well), and the nested contexts inherit it,
 * so no level below asks again. */
function exactRowSubtreeContext(
  source: RetainedTableAcquisition,
  row: TableRowLayoutInput,
  context: TableFragmentContext,
): TableFragmentContext {
  if (context.overBandExactRow === undefined && context.overBandCellUnit === undefined) return context;
  if (!rowRefersToFootnote(source, row)) return context;
  // Windows Word #2505: a single over-page line with a reference
  // below tblHeader follows normal mode-15 unit admission (84 + 110
  // on 100pt). The body queues its note for the next page.
  if (context.repeatedHeaderRowAdmission === 'next-unit' && source.input.rows[0]?.repeatedHeader
    && !row.repeatedHeader && row.heightRule === 'auto' && overPageLine(source, row, context)) return context;
  const { overBandExactRow: _exactRuleOff, overBandCellUnit: _cellUnitRuleOff, ...rest } = context;
  return Object.freeze(rest);
}


function overPageLine(source: RetainedTableAcquisition, row: TableRowLayoutInput, context: TableFragmentContext): boolean {
  const cell = row.cells[0];
  const block = cell?.blocks[0]?.layout;
  return cell !== undefined && row.cells.length === 1 && cell.blocks.length === 1 && block?.kind === 'paragraph'
    && block.lines.length === 1 && cellOfMeasuredLines(cell)
    && cellUnitMinimumPt(source, cell) > context.freshPageHeightPt + EPSILON_PT;
}

function headersCrowdOutSource(result: TableFragmentResult, context: TableFragmentContext): boolean {
  const fragment = result.fragment;
  if (!fragment || fragment.rows[0]?.ownership !== 'repeated-header') return false;
  // A note table's explicit policy retains its header rows with overflow.
  if (context.oversizedCellPolicy === 'overflow-first-unit') return false;
  if (context.availableHeightPt + EPSILON_PT < context.freshPageHeightPt) return false;
  return sourceCrowded(result, context);
}

/** Whether a fragment advances past its band or leaves its first source
 * content unpainted (firstSourceContentPastClip). */
function sourceCrowded(result: TableFragmentResult, context: TableFragmentContext): boolean {
  return result.fragment !== null
    && (result.fragment.advancePt > context.availableHeightPt + EPSILON_PT || firstSourceContentPastClip(result));
}

/**
 * LIBRARY_OVER_PAGE_TABLE_CELL_UNIT_CLIP, library policy (#2443): an empty
 * body interval holds one logical row per page, placed whole at the interval
 * start. The pass stops after one source row (takeTableFragmentPass); the
 * band it selects against only has to hold that row whole, the rest of a
 * continued row included, so it is the retained table's own extent plus the
 * row's: no page band, read in constant time. The row and every table nested
 * in it are then laid out whole, as on a page with room.
 */
function emptyBodyBandRowContext(
  source: RetainedTableAcquisition,
  cursor: TableFragmentCursor,
  context: TableFragmentContext,
): TableFragmentContext {
  const bandPt = Math.max(0, source.layout.flowBounds.heightPt, source.layout.advancePt)
    + paginationRowHeight(source, cursor.rowIndex);
  const bounds = Object.freeze({ ...context.placement.availableBounds, heightPt: bandPt });
  return Object.freeze({
    ...context,
    // The row is placed whole, at any height (TableFragmentContext.keepsOverBandFragment).
    keepsOverBandFragment: 'empty-body-band' as const,
    availableHeightPt: bandPt,
    freshPageHeightPt: bandPt,
    placement: Object.freeze({
      ...context.placement,
      container: Object.freeze({ ...context.placement.container, bounds: Object.freeze({ ...context.placement.container.bounds, heightPt: bandPt }) }),
      availableBounds: bounds,
    }),
  });
}

function takeTableFragmentPasses(
  source: RetainedTableAcquisition,
  cursor: TableFragmentCursor,
  context: TableFragmentContext,
): TableFragmentResult {
  const passLimit = scaleInternalLimit(TABLE_CONVERGENCE_PASS_LIMIT, layoutLimitScaleOf(context.services));
  let hints: ReadonlyMap<number, FragmentPositionHint> = new Map();
  for (let pass = 1; ; pass += 1) {
    const taken = takeTableFragmentPass(source, cursor, context, hints);
    const fragment = taken.result.fragment;
    if (!fragment || taken.used.size === 0) return taken.result;
    const keys = fragment.rows.map(rowTrackKey);
    // A position past the fragment (trimmed after selection) placed nothing.
    if ([...taken.used].every(([position, key]) => position >= keys.length || keys[position] === key)) {
      return taken.result;
    }
    if (pass >= passLimit) {
      throw new LayoutInvariantError(
        'NON_CONVERGENCE',
        `table fragment row tracks did not converge (${pass} passes)`,
      );
    }
    paragraphAcquisitionCacheOf(context.services)?.noteMiss();
    const tracks = laidOutTableTracks(
      { ...source.input, rows: taken.selected.map((selection) => selection.input) },
      fragment,
      context.placement,
    );
    // A position the latest fragment lacks keeps the hint of the last one
    // that held it.
    const next = new Map(hints);
    taken.selected.forEach((selection, position) => {
      next.set(position, Object.freeze({
        final: (candidate: TableRowLayoutInput) => tracks.row(position, candidate),
        placed: taken.placed.get(position),
        cut: taken.cut.get(position),
        resolved: selection.resolvedFloatingTables ?? [],
      }));
    });
    hints = next;
  }
}

// A continued note can span thousands of bands. Scan each immutable source
// once, then test a remaining suffix in O(1); neither this weak index nor its
// scalar arrays retain an expired acquisition. Ordinary table pagination keeps
// its established arithmetic/selection path (retainedRemainderFitsWithin).
const noteSourceMetrics = new WeakMap<RetainedTableAcquisition, {
  needsOrigins: boolean; suffixHeights: Float64Array;
}>();
function noteMetrics(source: RetainedTableAcquisition, chargeWork?: (units: number) => void) {
  let metrics = noteSourceMetrics.get(source);
  if (!metrics) {
    metrics = {
      needsOrigins: needsNestedPageOrigins(source, chargeWork),
      suffixHeights: retainedRowSuffixHeights(source, chargeWork),
    };
    noteSourceMetrics.set(source, metrics);
  }
  return metrics;
}

/** `suffix[i]`: the retained height of rows `i` and later. Every fragment of
 * a continued table asks whether its remaining rows fit, so the sums are
 * taken once per acquisition instead of once per fragment. */
const retainedRowSuffixes = new WeakMap<RetainedTableAcquisition, Float64Array>();
function retainedRowSuffixHeights(
  source: RetainedTableAcquisition,
  chargeWork?: (units: number) => void,
): Float64Array {
  let suffixHeights = retainedRowSuffixes.get(source);
  if (!suffixHeights) {
    const rows = source.layout.rows;
    suffixHeights = new Float64Array(rows.length + 1);
    for (let i = rows.length - 1; i >= 0; i--) {
      chargeWork?.(1);
      suffixHeights[i] = suffixHeights[i + 1]! + Math.max(0, rows[i]!.heightPt);
    }
    retainedRowSuffixes.set(source, suffixHeights);
  }
  return suffixHeights;
}

/** Whether the retained rows from `rowIndex` fit `limitPt`, decided as their
 * left-to-right sum decides it (the established arithmetic of ordinary table
 * pagination) without summing them for every fragment: the cached suffix sum
 * differs from that sum only by rounding, so it settles every case outside a
 * margin far wider than that rounding, and the rows are summed only inside
 * it. */
function retainedRemainderFitsWithin(source: RetainedTableAcquisition, rowIndex: number, limitPt: number): boolean {
  const suffixPt = retainedRowSuffixHeights(source)[rowIndex]!;
  const marginPt = 1e-9 * (1 + Math.abs(suffixPt) + Math.abs(limitPt));
  if (Math.abs(suffixPt - limitPt) > marginPt) return suffixPt <= limitPt;
  let heightPt = 0;
  for (let index = rowIndex; index < source.layout.rows.length; index += 1) {
    heightPt += Math.max(0, source.layout.rows[index]!.heightPt);
  }
  return heightPt <= limitPt;
}

// The leading header run of a retained table input, walked once per input
// rather than once per fragment.
const leadingHeaderCounts = new WeakMap<TableLayoutInput, number>();
function leadingHeaderCountOf(input: TableLayoutInput): number {
  let count = leadingHeaderCounts.get(input);
  if (count === undefined) leadingHeaderCounts.set(input, count = leadingHeaderCount(input));
  return count;
}

/** The least height the leading header rows of a table have at any width
 * and on any page, read once per input: their authored exact (§17.4.80)
 * and atLeast heights, which no width or page changes. Their content counts
 * nothing: the advance of a line can change with what the line holds
 * (document grid, inline objects, auto spacing). */
const leadingHeaderLeastHeights = new WeakMap<TableLayoutInput, number>();
function leadingHeaderLeastHeightOf(input: TableLayoutInput): number {
  let leastPt = leadingHeaderLeastHeights.get(input);
  if (leastPt !== undefined) return leastPt;
  leastPt = 0;
  for (const row of input.rows.slice(0, leadingHeaderCountOf(input))) {
    if (row.heightRule !== 'auto') leastPt += Math.max(0, row.heightPt ?? 0);
  }
  leadingHeaderLeastHeights.set(input, leastPt);
  return leastPt;
}

/** For the rest of a paragraph (blocksFrom), the paragraph its line count
 * goes on in. */
const wholeParagraphs = new WeakMap<ParagraphLayout, ParagraphLayout>();

/** The blocks of a cell from a position on. */
function blocksFrom(
  row: TableRowLayoutInput,
  cell: TableCellLayoutInput,
  from: Pick<MergedCellCarry, 'blockIndex' | 'paragraphLineStart' | 'cutParagraph'>,
  context: TableFragmentContext,
): readonly TableCellBlockInput[] {
  return cell.blocks.slice(from.blockIndex).map((block, offset) => {
    const paragraph = offset === 0 && from.paragraphLineStart > 0 ? paragraphAtCut(row, cell, from, context) : null;
    if (!paragraph) return block;
    const layout = paragraphSlice(paragraph, from.paragraphLineStart, paragraph.lines.length, context);
    wholeParagraphs.set(layout, paragraph);
    rememberCellParagraphSlice(layout, { paragraph, lineStart: from.paragraphLineStart });
    // The paragraph is cut already: §17.3.1.14 has no say in its rest.
    return { ...block, keepLines: false, layout };
  });
}

function cellAtColumns(
  row: TableRowLayoutInput,
  place: Pick<MergedCellCarry, 'columnStart' | 'columnSpan'>,
): number {
  return row.cells.findIndex((cell) => (
    cell.columnStart === place.columnStart && cell.columnSpan === place.columnSpan));
}

/** Whether two cursors of one position (cursorPosition) go on in the same lines,
 * those of nested tables included. */
function sameCutParagraphs(a: TableFragmentCursor, b: TableFragmentCursor): boolean {
  return a.cells.every((cell, index) => {
    const other = b.cells[index];
    return cell.cutParagraph === other?.cutParagraph && (cell.nestedCursor === null
      || (!!other?.nestedCursor && sameCutParagraphs(cell.nestedCursor, other.nestedCursor)));
  }) && (a.mergedCells ?? []).every((carry, index) => carry.cutParagraph === b.mergedCells?.[index]?.cutParagraph);
}

/** The latest continuation of a table (carriedMergeSource): a page may ask for
 * its own again, the next page does not. Only one is kept, because each has
 * row lists as long as the table's. */
const carriedMergeSources = new WeakMap<RetainedTableAcquisition, Readonly<{
  key: string;
  cursor: TableFragmentCursor;
  source: RetainedTableAcquisition;
}>>();

/**
 * The table as it goes on after a page cut a vertically merged cell
 * (WORD_MERGED_CELL_PAGE_CUT): the row of the cursor opens the merge with
 * what the cell has left, and the rows of the merge have the tracks that
 * content gives them. The rows above keep their inputs; nothing reads them
 * again.
 */
function carriedMergeSource(
  acquired: RetainedTableAcquisition,
  cursor: TableFragmentCursor,
  context: TableFragmentContext,
): RetainedTableAcquisition {
  const { headerPages: _pagesOnly, ...position } = cursor;
  const key = cursorPosition(position);
  const latest = carriedMergeSources.get(acquired);
  if (latest?.key === key && sameCutParagraphs(cursor, latest.cursor)) return latest.source;
  const { rowIndex } = cursor;
  const row = acquired.input.rows[rowIndex]!;
  const cells = [...row.cells];
  for (const carry of cursor.mergedCells ?? []) {
    const index = cellAtColumns(row, carry);
    const cell = row.cells[index]!;
    const opener = mergeOpeners(acquired).get(mergePlaceKey(row, cell)) ?? { cell, row };
    cells[index] = {
      ...opener.cell,
      id: cell.id,
      source: cell.source,
      borders: opener.cell === cell ? cell.borders : {
        ...cell.borders,
        left: opener.cell.borders.left,
        right: opener.cell.borders.right,
        insideV: opener.cell.borders.insideV,
      },
      ...(opener.cell === cell ? {} : { mergeOpenerExceptionBorders: opener.row.exceptionBorders }),
      blocks: blocksFrom(opener.row, opener.cell, carry, context),
    };
  }
  const carried: TableRowLayoutInput = { ...row, cells };
  const rows = [...acquired.input.rows];
  rows[rowIndex] = carried;
  const input: TableLayoutInput = { ...acquired.input, rows };
  shareRotatedCellReacquisition(acquired.input, input);
  const source: RetainedTableAcquisition = { ...acquired, input };
  // Only the rows of the merges have other tracks than before
  // (completedPartialRowWindowEnd), and the row after them ends their window.
  const first = cursor.rowFragmentIndex > 0
    ? remainingRowAtCursor(source, carried, cursor, context, new Map()) : carried;
  const windowEnd = completedPartialRowWindowEnd(first, rows, rowIndex, input.segmentOpeningLogicalRowIndex);
  const window = layoutTable({
    ...input,
    id: `${input.id}:carried-merge:${rowIndex}`,
    rows: [first, ...rows.slice(rowIndex + 1, windowEnd + 2)],
  }, context.placement, context.services).layout;
  const layoutRows = [...acquired.layout.rows];
  for (let index = rowIndex; index <= windowEnd; index += 1) {
    const { heightPt, contentHeightPt } = window.rows[index - rowIndex]!;
    layoutRows[index] = { ...layoutRows[index]!, heightPt, contentHeightPt };
  }
  const result: RetainedTableAcquisition = Object.freeze({
    ...source, layout: { ...acquired.layout, rows: layoutRows },
  });
  // What the rows of the whole table answer is not read from them again for
  // every page: the row of the cursor holds a part of what they hold.
  floatingTableIndexes.set(result, floatingTableIndexOf(acquired));
  mergeOpenersBySource.set(result, mergeOpeners(acquired));
  if (!needsNestedPageOrigins(acquired, context.chargeSourceScan)) markWithoutNestedPageOrigins(result);
  carriedMergeSources.set(acquired, { key, cursor, source: result });
  return result;
}

/** A continuation in the row of `cursor` goes on in the same table
 * (carriedMergeSource). */
function withCarriedMerges(cursor: TableFragmentCursor, result: TableFragmentResult): TableFragmentResult {
  const next = result.nextCursor;
  if (!cursor.mergedCells || !next || next.mergedCells || next.rowIndex !== cursor.rowIndex) return result;
  return Object.freeze({ ...result, nextCursor: Object.freeze({ ...next, mergedCells: cursor.mergedCells }) });
}

type CutMerge = Readonly<{ rowIndex: number; cellIndex: number; endRow: number }>;
type MergedCellPageCut = Readonly<{
  /** The rows of the page without the content of the merged cells. */
  source: RetainedTableAcquisition;
  merges: readonly CutMerge[];
}>;

/** Whether WORD_MERGED_CELL_PAGE_CUT covers a merged cell: lines of
 * horizontal text in rows of no exact height. Other content keeps the cut of
 * the row that opens the merge. */
function mergedCellHasMeasuredContent(
  source: RetainedTableAcquisition,
  merge: CutMerge,
): boolean {
  const cell = source.input.rows[merge.rowIndex]!.cells[merge.cellIndex]!;
  return !cell.verticalText
    && cell.blocks.every((block) => block.layout.kind === 'paragraph' && block.pageDependent !== true)
    && !floatingTableIndexOf(source).byHostCell.has(cell.id)
    && source.input.rows.slice(merge.rowIndex, merge.endRow + 1).every((row) => (
      row.heightRule !== 'exact' && row.cellSpacingPt <= 0 && !row.repeatedHeader));
}

/**
 * WORD_MERGED_CELL_PAGE_CUT: the merges whose rows go on past the page, or
 * end on it with content taller than the row that opens them. The rows of a
 * merge are admitted by their own tracks, so they are selected without that
 * content; its last row alone holds what the rows above it leave over.
 */
function mergedCellPageCut(
  source: RetainedTableAcquisition,
  cursor: TableFragmentCursor,
  availablePt: number,
  context: TableFragmentContext,
): MergedCellPageCut | null {
  if (!wordCutsMergedCellsBetweenRows(context) || (cursor.rowFragmentIndex > 0 && !cursor.mergedCells)) return null;
  const rows = source.input.rows;
  let leftPt = availablePt;
  let cutRow = cursor.rowIndex;
  const merges: CutMerge[] = [];
  for (; cutRow < rows.length; cutRow += 1) {
    rows[cutRow]!.cells.forEach((cell, cellIndex) => {
      // A cell the cursor is past the start of was placed before.
      const from = cutRow === cursor.rowIndex ? cursor.cells[cellIndex] : undefined;
      if (cell.verticalMerge !== 'restart' || (from && (from.blockIndex > 0 || from.paragraphLineStart > 0))) return;
      const endRow = mergeEndRow(rows, cutRow, cell.columnStart, cell.columnSpan);
      if (endRow > cutRow) merges.push({ rowIndex: cutRow, cellIndex, endRow });
    });
    const heightPt = source.layout.rows[cutRow]?.heightPt ?? 0;
    if (heightPt > leftPt + EPSILON_PT) break;
    leftPt -= heightPt;
  }
  const open = merges.filter((merge) => merge.endRow >= cutRow);
  const cut = open.every((merge) => mergedCellHasMeasuredContent(source, merge)) ? open : [];
  // A merge that ends on the page is admitted by its tracks as well: its
  // content stands beside all of its rows, not in the row that opens it.
  const ended = merges.filter((merge) => {
    const row = source.layout.rows[merge.rowIndex]!;
    return merge.endRow < cutRow && row.contentHeightPt > row.heightPt + EPSILON_PT
      && mergedCellHasMeasuredContent(source, merge);
  });
  if (cut.length + ended.length === 0) return null;
  const heightAbovePt = (merge: CutMerge): number => source.layout.rows
    .slice(merge.rowIndex, cutRow).reduce((sumPt, row) => sumPt + row.heightPt, 0);
  const selections = cut.map((merge) => {
    const cell = rows[merge.rowIndex]!.cells[merge.cellIndex]!;
    const heightPt = heightAbovePt(merge) + (merge.rowIndex === cutRow ? leftPt : 0)
      - sourceRowFootprintPt(source, merge.rowIndex);
    return selectMergedCell(source, cell, heightPt - cell.margins.topPt - cell.margins.bottomPt, context);
  });
  const pageRows = [...rows];
  const layoutRows = [...source.layout.rows];
  const replaceCell = (rowIndex: number, cellIndex: number, cell: TableCellLayoutInput): void => {
    const row = pageRows[rowIndex]!;
    pageRows[rowIndex] = { ...row, cells: row.cells.map((own, index) => (index === cellIndex ? cell : own)) };
    layoutRows[rowIndex] = { ...layoutRows[rowIndex]!, contentHeightPt: layoutRows[rowIndex]!.heightPt };
  };
  for (const { rowIndex } of ended) {
    // A merge beside it that keeps the earlier cut keeps the row's charge.
    if (merges.some((merge) => merge.rowIndex === rowIndex && !cut.includes(merge) && !ended.includes(merge))) continue;
    layoutRows[rowIndex] = { ...layoutRows[rowIndex]!, contentHeightPt: layoutRows[rowIndex]!.heightPt };
  }
  cut.forEach((merge, index) => {
    const cell = rows[merge.rowIndex]!.cells[merge.cellIndex]!;
    replaceCell(merge.rowIndex, merge.cellIndex, { ...cell, blocks: [] });
    if (merge.endRow !== cutRow) return;
    const lastIndex = cellAtColumns(rows[cutRow]!, cell);
    replaceCell(cutRow, lastIndex, {
      ...rows[cutRow]!.cells[lastIndex]!,
      verticalMerge: 'restart',
      margins: { ...cell.margins, topPt: 0 },
      blocks: blocksFrom(rows[merge.rowIndex]!, cell, selections[index]!.next, context),
    });
  });
  const input: TableLayoutInput = { ...source.input, rows: pageRows };
  shareRotatedCellReacquisition(source.input, input);
  const page: RetainedTableAcquisition = { ...source, input, layout: { ...source.layout, rows: layoutRows } };
  floatingTableIndexes.set(page, floatingTableIndexOf(source));
  return {
    source: page,
    merges: [...cut, ...ended],
  };
}

/** The lines of a merged cell that a height holds, from its first. */
function selectMergedCell(
  source: RetainedTableAcquisition,
  cell: TableCellLayoutInput,
  contentHeightPt: number,
  context: TableFragmentContext,
): SelectedCell {
  return selectCell(
    source, cell, emptyCellCursor(), Math.max(0, contentHeightPt),
    Math.max(0, context.freshPageHeightPt - cell.margins.topPt - cell.margins.bottomPt), true, context, new Map(),
  );
}

/** The selected rows with the content of the merged cells of `cut`: all of
 * it where the page holds the whole merge, else the lines down to the page
 * end, or to the end of the last row where no row is cut. */
function placeMergedCells(
  source: RetainedTableAcquisition,
  { merges }: MergedCellPageCut,
  selected: readonly SelectedRow[],
  cursor: TableFragmentCursor,
  next: TableFragmentCursor | null,
  context: TableFragmentContext,
): Readonly<{ selected: readonly SelectedRow[]; nextCursor: TableFragmentCursor | null }> {
  const placed = [...selected];
  const positionOf = (rowIndex: number): number => placed.findIndex((row) => (
    row.ownership === 'source' && row.logicalRowIndex === source.input.rows[rowIndex]!.logicalRowIndex));
  const replaceCell = (
    position: number, cellIndex: number, input: TableCellLayoutInput, range: readonly BlockContinuationRange[],
  ): void => {
    const row = placed[position]!;
    placed[position] = {
      ...row,
      wholeSource: false,
      input: { ...row.input, cells: row.input.cells.map((own, index) => (index === cellIndex ? input : own)) },
      ranges: row.ranges.map((own, index) => (index === cellIndex ? range : own)),
    };
  };
  // The last row of a merge held the rest of its cell for the selection only.
  for (const merge of merges) {
    const position = positionOf(merge.endRow);
    if (position < 0) continue;
    const row = source.input.rows[merge.endRow]!;
    const cellIndex = cellAtColumns(row, source.input.rows[merge.rowIndex]!.cells[merge.cellIndex]!);
    const cell = row.cells[cellIndex]!;
    replaceCell(position, cellIndex, { ...cell, id: placed[position]!.input.cells[cellIndex]!.id }, []);
  }
  const heights = layoutTable({
    ...source.input,
    id: `${source.input.id}:merged-cells:${context.page.occurrenceId}`,
    rows: placed.map((row) => row.input),
  }, context.placement, context.services).layout.rows.map((row) => row.heightPt);
  const rules = tableRowRuleInsetsPt({ ...source.input, rows: placed.map((row) => row.input) });
  const sumFrom = (values: readonly number[], from: number, to = values.length): number => (
    values.slice(from, to).reduce((sumPt, valuePt) => sumPt + valuePt, 0));
  // A row the page cuts goes on in the next fragment, so its merges reach the page end.
  const endPt = next && next.rowFragmentIndex > 0 ? context.availableHeightPt : sumFrom(heights, 0);
  const carries: MergedCellCarry[] = [];
  for (const merge of merges) {
    const position = positionOf(merge.rowIndex);
    if (position < 0) continue;
    const cell = source.input.rows[merge.rowIndex]!.cells[merge.cellIndex]!;
    if (!next || next.rowIndex > merge.endRow) {
      replaceCell(position, merge.cellIndex, cell, rowRanges({ ...source.input.rows[merge.rowIndex]!, cells: [cell] })[0]!);
      continue;
    }
    const selection = selectMergedCell(
      source, cell,
      endPt - sumFrom(heights, 0, position) - (rules.top[position] ?? 0) - (rules.bottom.at(-1) ?? 0)
        - cell.margins.topPt - cell.margins.bottomPt,
      context,
    );
    replaceCell(position, merge.cellIndex, cellInSplitRow(
      selection.input, `${cell.id}:fragment:${placed[position]!.fragmentIndex}:${merge.cellIndex}`,
    ), selection.range);
    if (selection.complete && next.rowIndex !== merge.rowIndex) continue;
    // Counted in the cell that opens the merge, also where this row already
    // went on with the rest of it (carriedMergeSource).
    const from = merge.rowIndex === cursor.rowIndex
      ? cursor.mergedCells?.find((carry) => carry.columnStart === cell.columnStart) : undefined;
    // This page may hold no line of the rest: it is still cut where it was.
    const rest = selection.next.blockIndex === 0 ? from : undefined;
    const cut = selection.next.cutParagraph;
    const cutParagraph = cut ? wholeParagraphs.get(cut) ?? cut : rest?.cutParagraph;
    carries.push(Object.freeze({
      columnStart: cell.columnStart,
      columnSpan: cell.columnSpan,
      blockIndex: (from?.blockIndex ?? 0) + selection.next.blockIndex,
      paragraphLineStart: selection.next.paragraphLineStart + (rest?.paragraphLineStart ?? 0),
      ...(cutParagraph ? { cutParagraph } : {}),
    }));
  }
  if (!next || carries.length === 0) return { selected: placed, nextCursor: next };
  const kept = next.rowIndex === cursor.rowIndex ? (cursor.mergedCells ?? []).filter((carry) => (
    !carries.some((own) => own.columnStart === carry.columnStart))) : [];
  const nextRow = source.input.rows[next.rowIndex]!;
  return {
    selected: placed,
    nextCursor: Object.freeze({
      ...next,
      cells: Object.freeze(next.cells.map((cell, index) => (
        carries.some((carry) => cellAtColumns(nextRow, carry) === index) ? emptyCellCursor() : cell))),
      mergedCells: Object.freeze([...kept, ...carries]),
    }),
  };
}

function takeTableFragmentPass(
  acquired: RetainedTableAcquisition,
  cursor: TableFragmentCursor,
  context: TableFragmentContext,
  hints: ReadonlyMap<number, FragmentPositionHint>,
): FragmentPass {
  let source = acquired;
  const selected: SelectedRow[] = [];
  /** The cantSplit row this pass hands to the row selection. */
  let splitCantSplitRowIndex = -1;
  let minimumRow: Pick<TableFragmentResult, 'minimumRowExtentPt'> = {};
  const admissionRows: TableRowLayoutInput[] = [];
  const spacedAdmissionTracks = source.input.rows[0]?.spacingGeometry
    ? tablePrefixTracks(source.input, context.services) : null;
  const used = new Map<number, string>();
  const placedAt = new Map<number, TableRowLayoutInput>();
  const cutAt = new Map<number, TableRowLayoutInput>();
  const passOf = (result: TableFragmentResult): FragmentPass => Object.freeze({
    result, selected, used, placed: placedAt, cut: cutAt,
  });
  // The row at `position` is prepared in the latest materialization's track
  // of it, else in the estimate.
  const frameAt = (position: number, seed?: TableRowLayoutInput): FragmentRowFrame => ({
    final: hints.get(position)?.final,
    seed,
    used: (row) => { used.set(position, rowTrackKey(row)); },
  });
  const trackAt = (
    position: number,
    offsetPt: number,
    inputOf: (candidate: TableRowLayoutInput, remaining: TableRowLayoutInput) => TableRowLayoutInput,
  ): RowTrack => {
    const final = hints.get(position)?.final;
    const estimate = aloneRowTrack(source, context, offsetPt);
    return (candidate, remaining) => {
      let laidOut: ReturnType<RowTrack>;
      if (final) {
        const input = inputOf(candidate, remaining);
        laidOut = { input, row: final(input) };
      } else {
        laidOut = estimate(candidate, remaining);
      }
      used.set(position, rowTrackKey(laidOut.row));
      return laidOut;
    };
  };
  const wholeInput = (candidate: TableRowLayoutInput) => candidate;
  if (cursor.rowIndex >= source.input.rows.length) {
    return passOf({ fragment: null, nextCursor: null, requiresFreshPage: false });
  }

  const registrySnapshot = context.floatingTableRegistry;
  if (registrySnapshot
    && registrySnapshot.flowDomainId.length === 0) {
    throw new Error('Floating table registry coordinate/domain mismatch');
  }
  let floatRegistry = Object.freeze([
    ...(registrySnapshot?.entries ?? []),
  ]) as readonly FloatRegistryEntryPt[];
  let floatParagraphId = registrySnapshot?.nextParagraphId ?? 0;
  let availablePt = Math.max(0, context.availableHeightPt);
  const pageOriginTracks = startFragmentRowTracks(source, context);
  // §17.4.49 repeats header rows on each page, but an empty body interval
  // (emptyBodyBand) holds one row per page: a repeated header would be that
  // unit on every page and the table would never progress. There the header
  // rows are not repeated (library policy, #2443;
  // LIBRARY_OVER_PAGE_TABLE_CELL_UNIT_CLIP), and neither the header rows nor
  // the fresh-band prefix tracks are read: one row per fragment must not cost
  // a walk of a table whose rows are all headers.
  const emptyBand = context.emptyBodyBand === true;
  const headerCount = emptyBand || cursor.omitHeaderOnce || context.omitsRepeatedHeaders === true
    ? 0 : leadingHeaderCountOf(source.input);
  const freshHeaderRows = spacedAdmissionTracks ? source.input.rows.slice(0, headerCount) : [];
  const freshSpacedAdmissionTracks = spacedAdmissionTracks && !emptyBand
    ? tablePrefixTracks(source.input, context.services) : null;
  if (cursor.rowIndex >= headerCount && cursor.rowIndex > 0 && headerCount > 0) {
    for (let rowIndex = 0; rowIndex < headerCount; rowIndex += 1) {
      const position = selected.length;
      const hint = hints.get(position);
      const acquiredHeader = placeRowNestedContent(source, rowForOccurrence(
        source,
        source.input.rows[rowIndex]!,
        'repeated-header',
        context,
      ), () => selected.map((item) => item.input), 'repeated-header', context, pageOriginTracks,
      undefined, undefined, frameAt(position, hint?.placed));
      placedAt.set(position, acquiredHeader);
      const preparedHeader = finalFrameRow(
        source,
        acquiredHeader,
        'repeated-header',
        trackAt(position, context.availableHeightPt - availablePt, wholeInput),
        context,
        floatRegistry,
        floatParagraphId,
        startTableFragmentCursor(),
        () => true,
        hint?.resolved,
      );
      const header = preparedHeader.row;
      const headerTrack = spacedAdmissionTracks?.row(admissionRows, header, context.placement);
      const heightPt = headerTrack
        ? headerTrack.flowBounds.yPt + headerTrack.heightPt - context.placement.cursor.yPt
          - (context.availableHeightPt - availablePt)
        : paginationRowHeightForOccurrence(source, header, rowIndex, context);
      // §17.4.49 repeats the header with the continued row. The explicit
      // fresh-band retention policy must reach the first source cell unit
      // even when its header already exhausts that band; retain both with
      // overflow, as for a source unit taller than the remaining header band.
      if (heightPt > availablePt + EPSILON_PT
        && !(context.oversizedCellPolicy === 'overflow-first-unit'
          && context.availableHeightPt >= context.freshPageHeightPt)) {
        const result = { fragment: null, nextCursor: cursor, requiresFreshPage: true };
        // A fresh page cannot repeat them either when this band is one the
        // next page does not enlarge (the test the source rows pass below
        // before asking for one, canProgressOnFreshPage), in every table
        // context (#2501), or, for an ordinary body table, when their
        // authored heights exceed every band of its section at every width
        // and on every page (#2495).
        if (context.availableHeightPt + EPSILON_PT >= context.freshPageHeightPt
          || (context.pageBandBoundPt !== undefined
            && leadingHeaderLeastHeightOf(source.input) > context.pageBandBoundPt + EPSILON_PT)) {
          repeatedHeadersExceedFreshBand.add(result);
        }
        return passOf(result);
      }
      selected.push(selectedWholeRow(
        header,
        'repeated-header',
        0,
        false,
        preparedHeader.resolved,
      ));
      admissionRows.push(header);
      floatRegistry = preparedHeader.registry;
      floatParagraphId = preparedHeader.nextParagraphId;
      availablePt -= heightPt;
    }
  }

  const repeatedHeaderHeightPt = context.availableHeightPt - availablePt;
  const freshSourceHeightPt = Math.max(
    0,
    context.freshPageHeightPt - repeatedHeaderHeightPt,
  );
  let nextCursor: TableFragmentCursor | null = cursor;
  let rowIndex = cursor.rowIndex;
  // Acquisition-time tracks of rows whose nested content is placed per page
  // (re-acquired anchor or text box paragraphs) are not their occurrence
  // tracks, so they never admit the remainder.
  const metrics = context.noteContinuation ? noteMetrics(source, context.chargeSourceScan) : undefined;
  const retainedRemainderFits = cursor.rowFragmentIndex === 0
    && cursor.cells.length === 0
    && !(metrics ? metrics.needsOrigins : needsNestedPageOrigins(source))
    && (metrics
      ? metrics.suffixHeights[cursor.rowIndex]! <= availablePt + EPSILON_PT
      : retainedRemainderFitsWithin(source, cursor.rowIndex, availablePt + EPSILON_PT));
  const mergeCut = retainedRemainderFits ? null : mergedCellPageCut(acquired, cursor, availablePt, context);
  if (mergeCut) source = mergeCut.source;
  let followsCompletedPartialRow = false;
  while (rowIndex < source.input.rows.length && rowIndex !== context.breakBeforeRowIndex) {
    // LIBRARY_OVER_PAGE_TABLE_CELL_UNIT_CLIP (#2443): one logical row per
    // empty-band fragment, whatever the band would still admit (a completed
    // continuation, a zero-height row); the next row starts the next page.
    if (context.emptyBodyBand === true && selected.some((item) => item.ownership === 'source')) break;
    const ownership: TableFragmentOwnership = 'source';
    // The context this row's nested content is taken in, on every page of
    // the row (exactRowSubtreeContext).
    const subtreeContext = exactRowSubtreeContext(source, source.input.rows[rowIndex]!, context);
    const rowCursor = rowIndex === cursor.rowIndex
      ? cursor
      : Object.freeze({ rowIndex, rowFragmentIndex: 0, cells: Object.freeze([]) });
    const occurrenceRow = rowAtCursor(rowForOccurrence(
      source,
      source.input.rows[rowIndex]!,
      ownership,
      context,
    ), rowCursor, context);
    const position = selected.length;
    const hint = hints.get(position);
    const acquiredRow = placeRowNestedContent(
      source, occurrenceRow, () => selected.map((item) => item.input), ownership, subtreeContext,
      pageOriginTracks, rowCursor, undefined, frameAt(position, hint?.placed),
    );
    placedAt.set(position, acquiredRow);
    const canTakeWhole = rowIndex !== cursor.rowIndex || cursor.rowFragmentIndex === 0;
    const preparedRow = canTakeWhole ? finalFrameRow(
      source,
      acquiredRow,
      ownership,
      trackAt(position, context.availableHeightPt - availablePt, wholeInput),
      subtreeContext,
      floatRegistry,
      floatParagraphId,
      rowCursor,
      (occurrence) => {
        const cellIndex = acquiredRow.cells.findIndex(
          (cell) => cell.id === occurrence.hostCellId,
        );
        const anchorBlockOffset = acquiredRow.cells[cellIndex]?.blocks.findIndex(
          (block) => block.sourceBlockIndex === occurrence.anchorBlockIndex,
        ) ?? -1;
        if (anchorBlockOffset < 0) return false;
        const cellCursor = rowCursor.cells[cellIndex] ?? emptyCellCursor();
        return cellCursor.blockIndex < anchorBlockOffset
          || (cellCursor.blockIndex === anchorBlockOffset
            && cellCursor.paragraphLineStart === 0);
      },
      hint?.resolved,
    ) : {
      row: acquiredRow,
      resolved: Object.freeze([]),
      registry: floatRegistry,
      nextParagraphId: floatParagraphId,
    };
    const row = preparedRow.row;
    // If every retained physical track fits, admit the canonical table by those
    // tracks. A vMerge owner's contentHeightPt spans its following tracks and
    // must not be charged again. When the remainder does cross the boundary,
    // keep the conservative content-aware height so partial rows and page-local
    // merge continuation ownership are derived before materialization.
    const retainedHeightPt = retainedRemainderFits || followsCompletedPartialRow
      ? paginationRowTrackHeightForOccurrence(source, row, rowIndex, context)
      : paginationRowHeightForOccurrence(source, row, rowIndex, context);
    // WORD_TABLE_CELL_SPACING_GEOMETRY: admission owns a page-local table,
    // including both outer gaps and table borders. Probe the same prefix
    // tracks materialization uses: a source row's original track can omit an
    // outer edge, while appending a row releases the preceding bottom edge.
    // The incremental probe resolves each committed row once and preserves
    // the previous admission path outside this measured class.
    const admittedRow = spacedAdmissionTracks?.row(admissionRows, row, context.placement);
    const wholeHeightPt = admittedRow
      ? admittedRow.flowBounds.yPt + admittedRow.heightPt - context.placement.cursor.yPt
        - (context.availableHeightPt - availablePt)
      : retainedHeightPt;
    if (canTakeWhole) {
      if (wholeHeightPt <= availablePt + EPSILON_PT && rowIndex !== context.cutRowIndex) {
        selected.push(selectedWholeRow(row, 'source', 0, false, preparedRow.resolved));
        admissionRows.push(row);
        floatRegistry = preparedRow.registry;
        floatParagraphId = preparedRow.nextParagraphId;
        availablePt -= wholeHeightPt;
        rowIndex += 1;
        nextCursor = rowIndex < source.input.rows.length
          ? Object.freeze({ rowIndex, rowFragmentIndex: 0, cells: Object.freeze([]) })
          : null;
        continue;
      }
    }

    // WORD_OVER_BAND_EXACT_ROW: a row of exact height that the band left
    // does not hold is one unit, never cut between its lines (cantSplit
    // changes nothing). It moves to a fresh band while one gives more room;
    // there it is selected whole, once, painted past the band (`unclipped`)
    // or clipped at the band end (`clip`), and the next row starts the next
    // page. Kept on the paths below, as before the rule: a row any of whose
    // cells opens or continues a vertical merge (the merged content the row
    // does not show continues in the following rows of the merge; where it
    // continues for a row taller than the page is unmeasured), in every mode
    // a row that refers to a footnote (its note placement is not modeled by
    // note admission; asked before anything else is decided, so the row is
    // laid out exactly as before), every table context that does not pass
    // the policy, and repeated header rows that leave the row no room at all
    // (unmeasured, as for cantSplit).
    if (canTakeWhole && row.heightRule === 'exact' && context.overBandExactRow !== undefined
      && wholeHeightPt > availablePt + EPSILON_PT) {
      const belowRepeatedHeaderRows = selected.some((item) => item.ownership === 'repeated-header');
      const exactRow = belowRepeatedHeaderRows && availablePt <= EPSILON_PT ? null : wordOverBandExactRow({
        policy: context.overBandExactRow,
        heightRule: row.heightRule,
        inVerticalMerge: row.cells.some((cell) => cell.verticalMerge !== 'none'),
        refersToFootnote: () => rowRefersToFootnote(source, row),
        belowRepeatedHeaderRows,
      });
      if (exactRow !== null) {
        if (selected.some((item) => item.ownership === 'source')) break;
        if (context.availableHeightPt + EPSILON_PT < context.freshPageHeightPt) {
          return passOf({ fragment: null, nextCursor: cursor, requiresFreshPage: true });
        }
        // Painted whole, the row keeps its vAlign (§17.4.83) against its
        // track. Clipped at the band end, its cells are laid out from their
        // top, as the earlier path laid out an over-band track it clipped
        // (partialRow `recovered`), so the band shows their first lines (a
        // centered or bottom cell there is unmeasured, WORD_OVER_BAND_EXACT_ROW).
        const topAligned: TableRowLayoutInput = row.cells.every((cell) => cell.verticalText || cell.vAlign === 'top')
          ? row
          : { ...row, cells: row.cells.map((cell) => (cell.verticalText ? cell : { ...cell, vAlign: 'top' as const })) };
        selected.push(exactRow === 'unclipped'
          ? {
              ...selectedWholeRow(row, 'source', 0, false, preparedRow.resolved),
              wholeSource: false,
              exactPastBand: true as const,
            }
          // Below repeated header rows: painted past the band from the row's
          // top for the height of a fresh band, the header rows above it.
          : exactRow === 'clip-from-row-top'
          ? {
              ...selectedWholeRow(topAligned, 'source', 0, false, preparedRow.resolved),
              wholeSource: false,
              exactPastBand: true as const,
              exactClipPt: context.availableHeightPt - availablePt + context.freshPageHeightPt,
            }
          // The clip is of the authored track: the overflow takes no
          // further page (materializeFragment chargesHiddenOverflow).
          : {
              ...selectedWholeRow(topAligned, 'source', 0, true, preparedRow.resolved),
              wholeSource: false,
              clipsAuthoredTrack: true as const,
            });
        floatRegistry = preparedRow.registry;
        floatParagraphId = preparedRow.nextParagraphId;
        nextCursor = rowIndex + 1 < source.input.rows.length
          ? Object.freeze({ rowIndex: rowIndex + 1, rowFragmentIndex: 0, cells: Object.freeze([]) })
          : null;
        break;
      }
    }

    // WORD_FLOATING_TABLE_TALL_ROW: such a row moves to a fresh page before
    // it is placed whole, once, or cut; any other is cut where it stands.
    const floatingRow = canTakeWhole && wholeHeightPt > availablePt + EPSILON_PT
      && wholeHeightPt > freshSourceHeightPt + EPSILON_PT
      ? wordFloatingTableTallRow(context.floatingTallRow, row, freshSourceHeightPt) : null;
    if (floatingRow === 'whole' || floatingRow === 'continue-from-page-start') {
      if (selected.some((item) => item.ownership === 'source')) break;
      if (context.availableHeightPt + EPSILON_PT < context.freshPageHeightPt) {
        return passOf({ fragment: null, nextCursor: cursor, requiresFreshPage: true });
      }
    }
    if (floatingRow === 'whole') {
      selected.push(selectedWholeRow(row, 'source', 0, false, preparedRow.resolved));
      floatRegistry = preparedRow.registry;
      floatParagraphId = preparedRow.nextParagraphId;
      nextCursor = rowIndex + 1 < source.input.rows.length
        ? Object.freeze({ rowIndex: rowIndex + 1, rowFragmentIndex: 0, cells: Object.freeze([]) })
        : null;
      break;
    }

    // Windows Word #2505, no compatibilityMode: a band-filling
    // header repeats with one whole row below it (2, 4, 1 lines).
    // The 84pt header likewise stays above a footnoted 110pt line.
    // Keep the earlier omission when the row starts off the page.
    const belowHeader = context.repeatedHeaderRowAdmission === 'whole-row' && canTakeWhole
      && row.heightRule === 'auto' && !row.cantSplit && repeatedHeaderHeightPt > 0
      && rowIndex === cursor.rowIndex && context.availableHeightPt + EPSILON_PT >= context.freshPageHeightPt
      && context.pagePlacement && context.pagePlacement.translationPt.yPt + repeatedHeaderHeightPt
        < context.pagePlacement.frames.page.heightPt - EPSILON_PT
      && row.cells.length === 1 && cellOfMeasuredLines(row.cells[0]!)
      && cellUnitRowEligible(source, row, context.freshPageHeightPt, true);
    const footnoted = belowHeader && rowRefersToFootnote(source, row);
    if (belowHeader && (footnoted ? overPageLine(source, row, context) : availablePt <= EPSILON_PT)) {
      selected.push({ ...selectedWholeRow(row, 'source', 0, false, preparedRow.resolved),
        wholeSource: false, wholePastBand: true, ...(footnoted ? { defersFootnote: true as const } : {}) });
      floatRegistry = preparedRow.registry;
      floatParagraphId = preparedRow.nextParagraphId;
      nextCursor = rowIndex + 1 < source.input.rows.length
        ? Object.freeze({ rowIndex: rowIndex + 1, rowFragmentIndex: 0, cells: Object.freeze([]),
            ...(footnoted ? { omitHeaderOnce: true as const } : {}) }) : null;
      break;
    }

    // A cantSplit row that already continues from an earlier page (it
    // exceeded every band and is fragmented like a row without the property,
    // `word-over-page-cant-split-clip`) is no longer kept whole: its
    // remainder is selected as any continuation is.
    // WORD_HEADER_ROW_KEPT_WHOLE: so is a leading header row, where the
    // context carries the measured over-band policy.
    const keptHeaderRow = !row.cantSplit && row.repeatedHeader && row.heightRule !== 'exact'
      && context.overBandCantSplitRow !== undefined && !emptyBand
      && rowIndex < leadingHeaderCountOf(source.input)
      && (context.overBandHeaderRowMoves === true
        || wholeHeightPt + context.availableHeightPt - availablePt <= context.freshPageHeightPt + EPSILON_PT);
    if ((row.cantSplit || keptHeaderRow) && canTakeWhole && floatingRow === null) {
      const selectedSourceRows = selected.some((item) => item.ownership === 'source');
      if (selectedSourceRows) break;
      const freshHeaderHeightPt = context.availableHeightPt - availablePt;
      const fitsFreshBand = wholeHeightPt + freshHeaderHeightPt
        <= context.freshPageHeightPt + EPSILON_PT;
      if (fitsFreshBand) {
        return passOf({ fragment: null, nextCursor: cursor, requiresFreshPage: true });
      }
      if (context.availableHeightPt + EPSILON_PT < context.freshPageHeightPt) {
        return passOf({ fragment: null, nextCursor: cursor, requiresFreshPage: true });
      }
      // `word-over-page-cant-split-clip`: compatibility-owned over-page cantSplit admission.
      const overBand = wordOverPageCantSplitRow({
        refersToFootnote: () => rowRefersToFootnote(source, row),
        hasSelectableUnit: () => tableRowHasSelectableUnits(source, row, context.chargeSourceScan),
        compatibility: context.compatibility,
        availableHeightPt: context.availableHeightPt,
        freshPageHeightPt: context.freshPageHeightPt,
        epsilonPt: EPSILON_PT,
        heightRule: row.heightRule,
        policy: context.overBandCantSplitRow,
      });
      // Repeated header rows that leave the row no room at all (a header as
      // tall as the band) are unmeasured: the row keeps the clip, and the
      // header rows are decided as before (headersCrowdOutSource).
      const placesWhole = overBand === 'whole' && availablePt > EPSILON_PT;
      if (overBand === 'continue') splitCantSplitRowIndex = rowIndex;
      if ((overBand === 'clip' && !keptHeaderRow) || overBand === 'whole') {
        selected.push(placesWhole
          ? {
              ...selectedWholeRow(row, 'source', 0, false, preparedRow.resolved),
              wholeSource: false,
              wholePastBand: true as const,
            }
          : selectedWholeRow(row, 'source', 0, true, preparedRow.resolved));
        floatRegistry = preparedRow.registry;
        floatParagraphId = preparedRow.nextParagraphId;
        nextCursor = rowIndex + 1 < source.input.rows.length
          ? Object.freeze({ rowIndex: rowIndex + 1, rowFragmentIndex: 0, cells: Object.freeze([]) })
          : null;
        break;
      }
    // ECMA-376 §17.4.6 permits a row taller than a full page to continue;
      // only the explicit compatibility mode clips it.
    }

    // An atLeast row of the height that its minimum gives it needs that
    // height with the borders and the cell spacing it brings to the page.
    const minimumHeightPt = canTakeWhole && row.heightRule === 'atLeast' && row.heightPt !== null
      ? row.heightPt + (admittedRow ? wholeHeightPt - admittedRow.heightPt : sourceRowFootprintPt(source, rowIndex))
      : null;
    if (canTakeWhole && wordRelocatesAuthoredHeightRowAtPageBoundary({
      compatibility: context.compatibility,
      heightRule: row.heightRule,
      nestedBeforeMode15: context.nestedBeforeMode15 === true,
      repeatedHeader: row.repeatedHeader,
      authoredHeightPt: minimumHeightPt !== null && context.nestedBeforeMode15 !== true
        && wholeHeightPt <= minimumHeightPt + EPSILON_PT ? wholeHeightPt : row.heightPt,
      availableHeightPt: availablePt,
      wholeHeightPt,
      freshAvailableHeightPt: freshSourceHeightPt,
      epsilonPt: EPSILON_PT,
    })) {
      if (minimumHeightPt !== null) {
        minimumRow = { minimumRowExtentPt: context.availableHeightPt - availablePt + minimumHeightPt };
      }
      if (selected.some((item) => item.ownership === 'source')) break;
      return passOf({ fragment: null, ...minimumRow, nextCursor: cursor, requiresFreshPage: true });
    }

    const canGainPageSpace = context.availableHeightPt + EPSILON_PT < context.freshPageHeightPt
      || selected.some((item) => item.ownership === 'source');
    const prefixGeometry = spacedAdmissionTracks && freshSpacedAdmissionTracks ? {
      current: (candidate: TableRowLayoutInput) => spacedAdmissionTracks.row(
        admissionRows, candidate, context.placement,
      ),
      fresh: (candidate: TableRowLayoutInput) => freshSpacedAdmissionTracks.row(
        rowIndex >= headerCount ? freshHeaderRows : [], candidate, context.placement,
      ),
    } : undefined;
    // The row is cut (or continued) here: its nested page-placed content is
    // placed against the occurrence this fragment selects, not the uncut row,
    // and so are its own positioned children's anchors. The probe is whatever
    // partialRow selects, exactly what materialization lays out: the
    // candidate itself for a completed first fragment proven to be its source
    // row, the kept selection for any other.
    const nestedTakes: NestedTakes = new Map();
    const selectionOf = (candidate: TableRowLayoutInput) => partialRow(
      source, candidate, rowCursor, availablePt, freshSourceHeightPt, canGainPageSpace, subtreeContext,
      nestedTakes, prefixGeometry,
      canTakeWhole && row.heightRule !== 'auto' && row.heightPt !== null
        && row.heightPt > availablePt + EPSILON_PT,
    );
    const cutOf = (candidate: TableRowLayoutInput): TableRowLayoutInput | null => (
      selectionOf(candidate).selected?.input ?? null
    );
    const continuing = rowCursor.rowFragmentIndex > 0;
    const cutRow = rowNeedsPageOrigins(source, occurrenceRow, context.chargeSourceScan)
      ? placeRowNestedContent(
        source, occurrenceRow, () => selected.map((item) => item.input), ownership, subtreeContext,
        pageOriginTracks, rowCursor, cutOf, frameAt(position, hint?.cut),
      )
      : acquiredRow;
    if (cutRow !== acquiredRow) cutAt.set(position, cutRow);
    const cutTrack = trackAt(
      position,
      context.availableHeightPt - availablePt,
      (candidate, remaining) => cutOf(candidate) ?? (continuing ? remaining : candidate),
    );
    let partial = selectionOf(cutRow);
    // The row `partial` was selected from.
    let partialOf = cutRow;
    let selectedPrepared: ReturnType<typeof finalFrameRow> | null = null;
    const visitedOwnershipStates = new Set<string>();
    // A selection that gave up a positioned child which had been placed: the
    // child pushed the text of its anchor over the page end.
    let withoutPushed: { partial: typeof partial; prepared: ReturnType<typeof finalFrameRow> } | null = null;
    while (partial.selected) {
      const transactionInputs = selectedOccurrenceKeys(source, partial.selected);
      const ownershipState = JSON.stringify([...transactionInputs].sort());
      if (visitedOwnershipStates.has(ownershipState)) {
        if (withoutPushed === null) {
          throw new LayoutInvariantError('NON_CONVERGENCE', 'Floating table selected ownership did not converge');
        }
        // Without the child the anchor fits again, and so on: the row is cut
        // above the anchor, which takes the child to the next page with it.
        const { prepared } = withoutPushed;
        partial = withoutPushed.partial;
        const kept = prepared.resolved.filter((placement) => (
          selectedOwnsOccurrence(source, partial.selected!, placement.source)));
        const occurrences = new Set(kept.map(({ occurrenceId }) => occurrenceId));
        selectedPrepared = {
          ...prepared,
          resolved: kept,
          registry: [...floatRegistry, ...prepared.registry.slice(floatRegistry.length)
            .filter(({ occurrenceId }) => occurrences.has(occurrenceId))],
        };
        break;
      }
      visitedOwnershipStates.add(ownershipState);
      selectedPrepared = finalFrameRow(
        source,
        cutRow,
        ownership,
        cutTrack,
        subtreeContext,
        floatRegistry,
        floatParagraphId,
        rowCursor,
        (occurrence) => transactionInputs.has(occurrenceSelectionKey(occurrence)),
        hint?.resolved,
      );
      // Placing the row's positioned children re-acquires their anchor
      // paragraphs, so the prepared row is selected again. A row with no
      // such child to place comes back as it went in, and its selection
      // stands: selecting it again would repeat every table nested in it.
      const reselection = selectedPrepared.row === partialOf
        ? partial
        : selectionOf(selectedPrepared.row);
      partialOf = selectedPrepared.row;
      if (!reselection.selected) {
        partial = reselection;
        break;
      }
      const reselectedInputs = selectedOccurrenceKeys(source, reselection.selected);
      partial = reselection;
      if (sameStringSet(transactionInputs, reselectedInputs)) break;
      if (reselectedInputs.size < transactionInputs.size && [...reselectedInputs].every((key) => transactionInputs.has(key))) {
        withoutPushed = { partial, prepared: selectedPrepared };
      }
      selectedPrepared = null;
    }
    if (partial.selected && selectedPrepared === null) {
      throw new LayoutInvariantError('NON_CONVERGENCE', 'Floating table selected ownership did not converge');
    }
    if (partial.selected) {
      const ownedResolved = selectedPrepared?.resolved ?? [];
      if (ownedResolved.some((placement) => (
        !selectedOwnsOccurrence(source, partial.selected!, placement.source)
      ))) {
        throw new Error('Floating table transaction included an unowned occurrence');
      }
      const baseRegistryLength = floatRegistry.length;
      const committedEntries = (selectedPrepared?.registry ?? floatRegistry)
        .slice(baseRegistryLength);
      selected.push({
        ...partial.selected,
        ...(row.cantSplit && context.overBandCantSplitRow === 'continue'
          && (splitCantSplitRowIndex === rowIndex || !canTakeWhole)
          ? { splitsCantSplitRow: true as const } : {}),
        ...(ownedResolved.length
          ? { resolvedFloatingTables: Object.freeze(ownedResolved) }
          : {}),
      });
      const partialTrack = partial.complete && partial.next.rowIndex < source.input.rows.length
        ? spacedAdmissionTracks?.row(admissionRows, partial.selected.input, context.placement)
        : null;
      admissionRows.push(partial.selected.input);
      floatRegistry = Object.freeze([...floatRegistry, ...committedEntries]);
      floatParagraphId += committedEntries.length;
      nextCursor = partial.next.rowIndex >= source.input.rows.length ? null : partial.next;
      if (partial.complete && partial.next.rowIndex < source.input.rows.length) {
        // A completed continuation can own vertically merged content whose
        // physical track is resolved only after following logical rows join the
        // same fragment. The measured spaced class keeps its prefix geometry;
        // other tables keep admitting those rows by their retained tracks.
        // Canonical materialization remains the final fit authority below.
        availablePt = partialTrack ? Math.max(0, context.availableHeightPt
          - (partialTrack.flowBounds.yPt + partialTrack.heightPt - context.placement.cursor.yPt))
          : Math.max(0, availablePt - completedPartialRowTrackHeight(
            source,
            partial.selected.input,
            rowIndex,
            context,
          ));
        followsCompletedPartialRow = true;
        rowIndex = partial.next.rowIndex;
        continue;
      }
    }
    break;
  }

  const sourceRows = selected.filter((row) => row.ownership === 'source');
  if (sourceRows.length === 0) {
    const canProgressOnFreshPage = context.availableHeightPt + EPSILON_PT < context.freshPageHeightPt;
    // A cantSplit row handed to the row selection that selected nothing of
    // it keeps the clip it had before `word-over-page-cant-split-clip`
    // fragmented such rows: fragmenting needs a unit a cell cursor can pass.
    if (!canProgressOnFreshPage && context.overBandCantSplitRow === 'continue'
      && source.input.rows[cursor.rowIndex]?.cantSplit === true) {
      return takeTableFragmentPass(acquired, cursor, { ...context, overBandCantSplitRow: undefined }, hints);
    }
    if (!canProgressOnFreshPage && context.reportsNoProgress) {
      return passOf({ fragment: null, nextCursor: cursor, requiresFreshPage: true });
    }
    // Nothing advances and no band is taller: select the rows that have
    // nothing left to select (TableFragmentContext.selectsRowsWithoutUnits).
    if (!canProgressOnFreshPage && context.selectsRowsWithoutUnits !== true) {
      return takeTableFragmentPass(acquired, cursor, { ...context, selectsRowsWithoutUnits: true }, hints);
    }
    if (!canProgressOnFreshPage) {
      throw new LayoutInvariantError(
        'NON_CONVERGENCE',
        'Table pagination cannot advance from a fresh page',
      );
    }
    return passOf({
      fragment: null,
      nextCursor: cursor,
      requiresFreshPage: true,
    });
  }
  // WORD_MERGED_CELL_PAGE_CUT: the rows were selected without the content of
  // the merged cells the page cuts; they get what the page holds of it.
  const rowsOf = (): readonly SelectedRow[] => {
    if (!mergeCut) return selected;
    const placed = placeMergedCells(acquired, mergeCut, selected, cursor, nextCursor, context);
    nextCursor = placed.nextCursor;
    return placed.selected;
  };
  let placedRows = rowsOf();
  let { fragment, pastBandPt } = materializeFragment(acquired, placedRows, context);
  // A picture of a cell never moves its row.
  void WORD_CELL_OWNED_ANCHOR_PAGE_CUT;
  // Before the clip of materializeFragment: rows are given back by the
  // extent the fragment needs, not by the extent the clip leaves it.
  const overBand = (): boolean => pastBandPt > EPSILON_PT
    || fragment.advancePt > context.availableHeightPt + EPSILON_PT;
  {
    // A producer row that cuts in place (TableRowFormatInput.cutsInPlace),
    // admitted whole only because whole-row selection does not reserve the
    // fragment's appended bottom rule, is cut so the rule fits, as
    // LibreOffice cuts it, instead of being deferred whole below. An exact
    // row is not cut (LibreOffice moves it whole too).
    const last = selected.at(-1);
    const row = last && sourceRowFor(source, last.logicalRowIndex);
    if (overBand()
      && context.cutRowIndex === undefined
      && last?.ownership === 'source'
      && last.fragmentIndex === 0
      && row?.cutsInPlace === true
      && row.heightRule !== 'exact') {
      return takeTableFragmentPass(acquired, cursor, {
        ...context,
        cutRowIndex: inputRowIndexOf(source, last.logicalRowIndex),
      }, hints);
    }
  }
  while (overBand()) {
    const last = selected.at(-1);
    const sourceCount = selected.filter((row) => row.ownership === 'source').length;
    // Only a first-fragment source row is a legal trim boundary. Materializing
    // a fragment-truncated vMerge span relocates the owner's deficit into the
    // span's last row (table.ts resolveRowHeights), which can grow a trailing
    // partial row past the budget its lines were selected against. Such a row
    // has emitted nothing yet, so deferring it whole loses no content; a later
    // fragment (fragmentIndex > 0) or a non-source row would.
    const trimmableSourceRow = last?.ownership === 'source'
      && last.fragmentIndex === 0;
    if (!trimmableSourceRow || sourceCount <= 1) break;
    selected.pop();
    nextCursor = Object.freeze({
      rowIndex: inputRowIndexOf(source, last.logicalRowIndex),
      rowFragmentIndex: 0,
      cells: Object.freeze([]),
    });
    placedRows = rowsOf();
    ({ fragment, pastBandPt } = materializeFragment(acquired, placedRows, context));
  }
  if (mergeCut) selected.splice(0, selected.length, ...placedRows);
  if (fragment.advancePt > context.availableHeightPt + EPSILON_PT
    && context.availableHeightPt + EPSILON_PT < context.freshPageHeightPt
    && fragment.advancePt <= context.freshPageHeightPt + EPSILON_PT) {
    return passOf({ fragment: null, nextCursor: cursor, requiresFreshPage: true });
  }
  return passOf({
    fragment,
    // Every row of the table, each selected as its whole source: a
    // continuation on either side, a repeated header or a deferred row leaves
    // the selection short of that.
    ...(selected.length === source.input.rows.length && selected.every((row) => row.wholeSource)
      ? { wholeSource: true as const } : {}),
    ...(selected.some((row) => row.clipsAuthoredTrack === true) ? { clipsAuthoredTrack: true as const } : {}),
    ...(selected.some((row) => row.wholePastBand === true) ? { wholePastBand: true as const } : {}),
    ...(selected.some((row) => row.exactPastBand === true) ? { exactRowPastBand: true as const } : {}),
    ...(selected.some((row) => row.cellUnitPastBand === true) ? { cellUnitPastBand: true as const } : {}),
    ...(selected.some((row) => row.defersFootnote === true) ? { defersFootnote: true as const } : {}),
    ...minimumRow,
    nextCursor,
    requiresFreshPage: false,
    floatingTablePlacements: fragment.resolvedFloatingTables,
    ...(registrySnapshot ? {
      floatingTableRegistryDelta: (() => {
        const selectedEntries = floatRegistry.slice(registrySnapshot.entries.length).filter((entry) => (
          fragment.resolvedFloatingTables.some(
            (placement) => placement.occurrenceId === entry.occurrenceId,
          )
        ));
        return floatingTableRegistryDelta(
          registrySnapshot,
          selectedEntries,
          registrySnapshot.nextParagraphId + selectedEntries.length,
        );
      })(),
    } : {}),
  });
}
