import type { LineBoundary } from '../line-layout.js';
import type { ParagraphBoxSplit } from './compat-profile.js';
import type {
  BorderSpec,
  CellBorders,
  TableBorders,
} from '../types.js';
import type { ParagraphLayoutSource } from './text.js';
import type { TableLayoutSource } from './table-source-acquisition.js';
import {
  acquireTableCellBlocks,
  cellParagraphOwnsNoFlow,
} from './table-cell-blocks.js';
import type { ParagraphBorderEdges } from './paragraph-border-adjacency.js';
import type { ParagraphGapFold } from './paragraph-spacing.js';
import { collapsedRowSideRuleWidthsPt, widestSideRulesAlongMergePt, layoutTable, measureTableCellBlockFlowHeightPt, tableRowRuleInsetsPt } from './table.js';
import { tableCellHorizontalSpacingInsets } from './table-columns.js';
import { wordAtLeastRowMinimumPt, wordMode15BorderShiftPt, wordRowCellMargins, wordTableBorderBand } from './table-compatibility.js';
import { unmeasuredTableMemberDecision, type LogicalTableDecision, type TableMemberDecision } from './table-layout-decision.js';
import { snapshotPlainData } from './plain-data.js';
import { paragraphInSplitRow } from './paragraph-slice.js';
import { sourceKey } from './source-key.js';
import {
  leadingCellOwnerCarrier,
  tableRowsElectCarriers,
  CELL_OWNED_TABLE,
  type TableOwnerContext,
} from './table-owner-runs.js';
import { eastAsianUprightPaintOps, uprightFrameRuby, uprightFrameSidewaysOffsetPt } from './vertical-glyph-orientation.js';
import type {
  FloatingTablePositionInput,
  DrawingMLCollisionEntryPt,
  LayoutServices,
  LayoutNodeId,
  PaintNode,
  ParagraphLayout,
  TableBorderInput,
  TableCellBlockInput,
  TableCellVerticalMode,
  TableEdgeInputs,
  TableFormatInput,
  TableLayout,
  TableLayoutInput,
  TableRowLayoutInput,
  SourceRef,
  WrapExclusion,
} from './types.js';

export interface RetainedTableColumns {
  readonly widthsPt: readonly number[];
  readonly contentInset?: boolean;
}

export interface RetainedTableAcquisitionDependencies<State> {
  tableDecision?(
    table: TableLayoutSource, contentWidthPt: number, state: State,
    hostCellRuleInsetPt?: Readonly<{ leftPt: number; rightPt: number }>,
  ): LogicalTableDecision;
  layoutServices(state: State): LayoutServices | undefined;
  /** DocxCompatProfile.paragraphBorderBoxSplitsOnEdgeChange of the document. */
  splitsChangedBorderBox(state: State): ParagraphBoxSplit;
  /** The document's paragraph gap fold. Absent: `maximum`. */
  paragraphGapFold?(state: State): ParagraphGapFold;
  /** WORD_CELL_WIDOW_CONTROL. */
  cellWidowControl?(state: State): boolean;
  /** DocxCompatProfile.rotatedTextSizesTable. Absent: false. */
  rotatedTextSizesTable?(state: State): boolean;
  /** Not DocxCompatProfile.rowMinimumInsideCellMargins: the vertical cell
   * margins are each cell's own, inside the row minimum. Absent: false. */
  rowMinimumHoldsCellMargins?(state: State): boolean;
  /** DocxCompatProfile.nestedTableHeaderRows is `repeat`. Absent: `once`. */
  nestedTablesRepeatHeaderRows?(state: State): boolean;
  /** WORD_REPEATED_HEADER_ROW_FIELD_COPY: `state` with the page-number facts
   * of another physical page, for a rotated cell of a repeated header row
   * acquired again at a fragment's line length (layoutTableFragment). */
  withFieldPage?(state: State, fieldPageIndex: number): State;
  tableFormat(table: TableLayoutSource): TableFormatInput;
  resolveColumns(table: TableLayoutSource, contentWidthPt: number, state: State, decision?: LogicalTableDecision): RetainedTableColumns;
  createCellState(state: State, contentWidthPt: number, cell: TableLayoutSource['rows'][number]['cells'][number],
    verticalMode: TableCellVerticalMode | undefined,
    /** layoutInCellAnchorCellHeightPt: the content height of the cell box
     * its layoutInCell anchors align in; null where the cell has none. */
    anchorCellMinimumHeightPt?: number | null,
    exactRow?: boolean): State;
  acquireParagraph(
    state: State,
    paragraph: ParagraphLayoutSource,
    contentWidthPt: number,
    sourcePath: readonly number[],
    flowDomainId: string,
    paragraphBorderEdges?: ParagraphBorderEdges,
    inheritedAuthority?: Readonly<{
      exclusions: readonly WrapExclusion[];
      collisions: readonly DrawingMLCollisionEntryPt[];
    }>,
    source?: SourceRef,
    /** Lays out only the text after this place (CellParagraphCut). */
    continuation?: Readonly<{ boundary: LineBoundary; sourceRangeStart: number }>,
  ): ParagraphLayout;
  registerFloatingTable(
    state: State,
    request: Readonly<{
      child: TableLayout;
      positioning: FloatingTablePositionInput;
      overlap: 'never' | 'overlap';
    }>,
  ): Readonly<{ xPt: number; yPt: number }> | null;
  advanceState(state: State, advancePt: number): void;
}

/**
 * The finished geometry and the immutable semantic input that produced it travel
 * together. Pagination may derive page-local row and border geometry from the
 * input, while ordinary paint consumes the finished layout without measuring.
 */
export interface RetainedTableAcquisition {
  readonly input: TableLayoutInput;
  readonly layout: TableLayout;
  readonly nestedById: Readonly<Record<string, RetainedTableAcquisition>>;
  readonly floatingTables: readonly NestedFloatingTableOccurrence[];
}

/**
 * A cell-owned out-of-flow occurrence. The retained table is referenced by id
 * rather than embedded again so layout and paint cannot count the same child as
 * both an ordinary block and a floating placement.
 */
export interface NestedFloatingTableOccurrence {
  readonly hostCellId: LayoutNodeId;
  readonly sourceBlockIndex: number;
  readonly anchorBlockIndex: number;
  readonly tableId: LayoutNodeId;
  readonly overlap: 'never' | 'overlap';
  readonly positioning: FloatingTablePositionInput;
  readonly acquiredTextOffsetPt?: Readonly<{ xPt: number; yPt: number }>;
}

const pagePlacedContentTables = new WeakMap<RetainedTableAcquisition, boolean>();
const nestedPageOriginTables = new WeakMap<RetainedTableAcquisition, boolean>();
const pageOriginRows = new WeakMap<RetainedTableAcquisition, WeakMap<TableRowLayoutInput, boolean>>();
const pageReusableTables = new WeakMap<RetainedTableAcquisition, boolean>();
const noteSplittableTables = new WeakMap<RetainedTableAcquisition, boolean>();

/**
 * Whether this table, laid out whole at a known page origin, has anything to
 * place on the page: a §17.4.57 positioned table of its own or below an
 * in-flow nested table at any depth, a positioned table's own positioned
 * children, or a cell paragraph's text box whose story holds such content.
 * Only a paginated table's direct positioned children are resolved by its
 * own fragment (table-pagination.ts finalFrameRow); every deeper one is
 * placed through the page origin of the table that holds it
 * (table-pagination.ts layoutNestedWhole).
 */
export function hasPagePlacedContent(source: RetainedTableAcquisition, chargeWork?: (units: number) => void): boolean {
  const known = pagePlacedContentTables.get(source);
  if (known !== undefined) return known;
  const result = source.floatingTables.length > 0 || needsNestedPageOrigins(source, chargeWork);
  pagePlacedContentTables.set(source, result);
  return result;
}

/** Whether placing this table needs the page origin of a block inside it:
 * an in-flow nested table, a positioned child or a text box with page-placed
 * content. The immutable table-level answer is cached too: even iterating
 * already-indexed rows on each continuation would rescan a long table. */
export function needsNestedPageOrigins(source: RetainedTableAcquisition, chargeWork?: (units: number) => void): boolean {
  const known = nestedPageOriginTables.get(source);
  if (known !== undefined) return known;
  const result = source.input.rows.some((row) => rowNeedsPageOrigins(source, row, chargeWork))
    || source.floatingTables.some((occurrence) => {
      chargeWork?.(1);
      const positioned = source.nestedById[occurrence.tableId];
      return positioned !== undefined && hasPagePlacedContent(positioned, chargeWork);
    });
  nestedPageOriginTables.set(source, result);
  return result;
}

/** Record that `table` holds nothing but content of a table that needs no page
 * origins, so its rows are not asked again. */
export function markWithoutNestedPageOrigins(table: RetainedTableAcquisition): void {
  nestedPageOriginTables.set(table, false);
}

/** A cell paragraph whose text boxes hold page-placed content: their stories'
 * page frames need the paragraph's page position (paragraph-acquisition-options.ts
 * hostFlowPageTranslationPt), which only the table's pagination knows in a
 * cell. */
export function paragraphHasBandDependentTextBoxes(layout: ParagraphLayout, chargeWork?: (units: number) => void): boolean {
  chargeWork?.(layout.textBoxes.length);
  return layout.textBoxes.some((textBox) => textBox.story.bandDependent === true);
}

/** A cell block whose placement needs its page origin. */
export function blockNeedsPageOrigin(
  source: RetainedTableAcquisition,
  block: TableCellBlockInput,
  chargeWork?: (units: number) => void,
): boolean {
  chargeWork?.(1);
  if (block.layout.kind === 'paragraph') return paragraphHasBandDependentTextBoxes(block.layout, chargeWork);
  if (block.layout.kind !== 'table') return false;
  const nested = source.nestedById[block.layout.id];
  return nested !== undefined && hasPagePlacedContent(nested, chargeWork);
}

/** Pure memoization of immutable semantic rows, scoped to their acquisition:
 * a continued tall row must not rescan its original blocks for every cut.
 * Occurrence rows have their own identities and therefore their own answers.
 * Weak ownership releases both levels with the acquisition/row. Recovery
 * debits each cache-miss source visit before scanning; cache hits do no scan. */
export function rowNeedsPageOrigins(
  source: RetainedTableAcquisition,
  row: TableRowLayoutInput,
  chargeWork?: (units: number) => void,
): boolean {
  let rows = pageOriginRows.get(source);
  if (!rows) {
    rows = new WeakMap();
    pageOriginRows.set(source, rows);
  }
  const known = rows.get(row);
  if (known !== undefined) return known;
  chargeWork?.(1);
  const result = row.cells.some((cell) => {
    chargeWork?.(1);
    return cell.blocks.some((block) => blockNeedsPageOrigin(source, block, chargeWork));
  });
  rows.set(row, result);
  return result;
}

function retainedNodeIsReusableAcrossPages(
  node: PaintNode,
  visited: Set<PaintNode>,
  allowCellAnchors: boolean,
  chargeWork?: (units: number) => void,
): boolean {
  chargeWork?.(1);
  if (visited.has(node)) return true;
  visited.add(node);
  if (node.kind === 'drawing') {
    const anchor = node.anchorLayer;
    return anchor === undefined || (
      allowCellAnchors
      && anchor.layoutInCell === true
      && anchor.horizontalOwnership === 'host'
      && anchor.verticalOwnership === 'host'
      && anchor.pageDependent !== true
      && anchor.storyPagePosition !== true
    );
  }
  if (node.kind === 'paragraph') {
    chargeWork?.(node.drawings.length + node.textBoxes.length);
    return node.lines.every((line) => {
      chargeWork?.(1 + line.placements.length);
      return !line.placements.some((placement) => {
        if (placement.kind === 'text') chargeWork?.(placement.sourceRuns?.length ?? 0);
        return placementDependsOnPage(placement);
      });
    })
      && node.drawings.every((drawing) => (
        retainedNodeIsReusableAcrossPages(drawing, visited, allowCellAnchors, chargeWork)
      ))
      && node.textBoxes.every((textBox) => (
        retainedNodeIsReusableAcrossPages(textBox, visited, allowCellAnchors, chargeWork)
      ));
  }
  if (node.kind === 'textbox' || node.kind === 'note') {
    return node.story.bandDependent !== true && node.story.blocks.every((block) => (
      retainedNodeIsReusableAcrossPages(block, visited, allowCellAnchors, chargeWork)
    ));
  }
  return node.rows.every((row) => {
    chargeWork?.(1 + row.cells.length);
    return row.cells.every((cell) => cell.blocks.every((block) => (
      retainedNodeIsReusableAcrossPages(block.layout, visited, allowCellAnchors, chargeWork)
    )));
  })
    && (node.floatingTables ?? []).every((placement) => (
      retainedNodeIsReusableAcrossPages(placement.child, visited, allowCellAnchors, chargeWork)
    ))
    && (node.resolvedFloatingTables ?? []).every((placement) => (
      retainedNodeIsReusableAcrossPages(placement.child, visited, allowCellAnchors, chargeWork)
    ));
}

/**
 * Whether a retained acquisition can serve every page of a layout session
 * unchanged at the same inline extent. Two classes of baked geometry vary by
 * destination page:
 *
 * - PAGE-field (ECMA-376 §17.16.5.44) text. Blocks carrying it are flagged
 *   `pageDependent` and re-acquired per destination page during pagination
 *   (TableFragmentContext.reacquirePageDependentBlock), but only on paths that
 *   provide that hook, so a reusable acquisition must not contain them.
 * - Anchored drawings except when both axes resolve in the cell's local
 *   frames without reading destination-page inputs, and text-box stories
 *   with page-placed content. The public shape bridge does not supply this
 *   cell-frame contract and can read page margins even on host-owned axes.
 *
 * Cell-owned wraps and collisions are acquired in the cell's own registry.
 * Cell-top coordinates and split-row translations are also cell-relative:
 * pagination supplies the cell or paragraph origin for each occurrence.
 *
 * The remaining folded inputs (note numbers, numbering markers, current date)
 * are constant within one body layout session. Plain retained geometry stays
 * table/cell-relative; the graph walk below rejects page/section-sensitive
 * fields and anchors even when they are nested in a text-box story.
 */
function retainedTableAcquisitionGraphIsReusableAcrossPages(
  acquisition: RetainedTableAcquisition,
  visited: Set<PaintNode>,
  allowCellAnchors: boolean,
  chargeWork?: (units: number) => void,
): boolean {
  const rowsAreReusable = acquisition.input.rows.every((row) => {
    chargeWork?.(1 + row.cells.length);
    return row.cells.every((cell) => cell.blocks.every((block) => {
      chargeWork?.(1);
      return block.pageDependent !== true
        && retainedNodeIsReusableAcrossPages(block.layout, visited, allowCellAnchors, chargeWork);
    }));
  });
  return rowsAreReusable
    && Object.values(acquisition.nestedById).every(
      (nested) => {
        chargeWork?.(1);
        return retainedTableAcquisitionGraphIsReusableAcrossPages(nested, visited, allowCellAnchors, chargeWork);
      },
    );
}

export function retainedTableAcquisitionIsReusableAcrossPages(
  acquisition: RetainedTableAcquisition,
  chargeWork?: (units: number) => void,
  purpose: 'reuse' | 'note-split' = 'reuse',
): boolean {
  // Registration can revisit an acquisition. Its immutable dependency graph
  // needs only one walk, with recovery charging that walk before each visit.
  const cache = purpose === 'note-split' ? noteSplittableTables : pageReusableTables;
  const known = cache.get(acquisition);
  if (known !== undefined) return known;
  const result = retainedTableAcquisitionGraphIsReusableAcrossPages(
    acquisition,
    new Set<PaintNode>(),
    purpose === 'reuse',
    chargeWork,
  );
  cache.set(acquisition, result);
  return result;
}

function nextRegularParagraphIndex(
  content: TableLayoutSource['rows'][number]['cells'][number]['content'],
  afterIndex: number,
): number {
  const anchorBlockIndex = content.findIndex((element, index) => (
    index > afterIndex
      && element.type === 'paragraph'
      && element.framePr == null
  ));
  if (anchorBlockIndex < 0) {
    throw new Error('A nested floating table requires a following regular paragraph anchor');
  }
  return anchorBlockIndex;
}

function retainedBorder(border: BorderSpec | null): TableBorderInput | null {
  if (!border) return null;
  const authored = border.color ?? '000000';
  return Object.freeze({
    ...wordTableBorderBand(border.style, border.width),
    color: authored.startsWith('#') ? authored : `#${authored}`,
    authoredStyle: border.style,
  });
}

function retainedEdges(edges: CellBorders | TableBorders): TableEdgeInputs {
  return Object.freeze({
    top: retainedBorder(edges.top),
    right: retainedBorder(edges.right),
    bottom: retainedBorder(edges.bottom),
    left: retainedBorder(edges.left),
    insideH: retainedBorder(edges.insideH),
    insideV: retainedBorder(edges.insideV),
  });
}

/**
 * The collapsed side rules of every cell of `table`, by row and by the
 * cell's first grid column, in a grid of `columnCount` columns. Spaced cells
 * keep their own boxes and have none. The cell that opens a vertical merge,
 * carried from row to row, owns the side rules of all its rows, with the row
 * exception of its own row. Column sizing and cell layout both read this.
 */
export function tableSideRulesByRow(
  table: TableLayoutSource,
  format: TableFormatInput,
  columnCount: number,
): ReadonlyMap<number, Readonly<{ leftPt: number; rightPt: number; continues: boolean }>>[] {
  type SourceCell = TableLayoutSource['rows'][number]['cells'][number];
  const openers = new Map<number, Readonly<{ cell: SourceCell; rowIndex: number }>>();
  return table.rows.map((row, rowIndex) => {
    const rowFormat = format.rows[rowIndex];
    let start = Math.max(0, Math.min(columnCount, row.gridBefore ?? 0));
    const skeleton = row.cells.map((cell) => {
      const columnStart = start;
      const columnSpan = Math.min(Math.max(1, cell.colSpan), Math.max(0, columnCount - columnStart));
      start += columnSpan;
      if (cell.vMerge === true) openers.set(columnStart, { cell, rowIndex });
      else if (cell.vMerge !== false) openers.delete(columnStart);
      const opener = cell.vMerge === false ? openers.get(columnStart) : undefined;
      if (!opener) return { borders: retainedEdges(cell.borders), columnStart, columnSpan };
      const openerException = format.rows[opener.rowIndex]?.exception?.borders;
      return { borders: retainedEdges(opener.cell.borders), columnStart, columnSpan,
        ownerException: openerException ? retainedEdges(openerException) : null };
    });
    const widths = (rowFormat?.cellSpacingPt ?? 0) > 0 ? [] : collapsedRowSideRuleWidthsPt(
      skeleton,
      retainedEdges(table.borders),
      rowFormat?.exception?.borders ? retainedEdges(rowFormat.exception.borders) : null,
      rowIndex, table.rows.length, columnCount, table.bidiVisual === true,
    );
    return new Map(skeleton.flatMap((entry, cellIndex) => (widths[cellIndex]
      ? [[entry.columnStart, { ...widths[cellIndex]!, continues: row.cells[cellIndex]!.vMerge === false }] as const]
      : [])));
  });
}


function physicalAlignment(
  value: string | null | undefined,
  bidiVisual: boolean,
): TableLayoutInput['alignment'] {
  if (value === 'center') return 'center';
  const trailing = value === 'right' || value === 'end';
  return (bidiVisual ? !trailing : trailing) ? 'right' : 'left';
}

function paragraphHasPageDependency(layout: ParagraphLayout): boolean {
  return layout.lines.some((line) => line.placements.some(placementDependsOnPage));
}

/** A PAGE field result is its own placement, or (same formatting as the
 * text before it) one owner range of a shared glyph sequence. */
function placementDependsOnPage(placement: ParagraphLayout['lines'][number]['placements'][number]): boolean {
  return placement.kind === 'text' && (
    placement.dependency === 'page'
    || placement.sourceRuns?.some((owner) => owner.dependency === 'page') === true
  );
}

/** The largest page dimension Word can author (MS-DOC 2.6.4 sprmSXaPage /
 * sprmSYaPage: at most 31680 twips = 1584pt). A rotated line can never be
 * longer than a page, so this bound is the line length of rotated text that
 * nothing wraps yet. */
const MAXIMUM_ROTATED_LINE_LENGTH_PT = 1584;
const ROTATED_LINE_LENGTH_EPSILON_PT = 0.01;

interface RotatedCellAcquisition {
  readonly rowIndex: number;
  readonly cellIndex: number;
  readonly margins: Readonly<{ top: number; bottom: number }>;
  /** `fieldPageIndex`: the page whose fields the cell shows, when not the
   * page it was acquired for (WORD_REPEATED_HEADER_ROW_FIELD_COPY). */
  reacquire(lineLengthPt: number, fieldPageIndex?: number): TableLayoutInput['rows'][number]['cells'][number]['blocks'];
}

type TableCellLayoutInput = TableLayoutInput['rows'][number]['cells'][number];

/** Each retained table's rotated cell acquisitions by cell source, so a
 * page-local fragment or owner segment of the table can acquire their lines
 * again at its own length (layoutTableFragment). Keyed by the acquisition's
 * retained input; a projection with its own input (an owner segment) shares
 * them through shareRotatedCellReacquisition. The source survives the
 * per-occurrence cell copies pagination makes and the parts of a row broken
 * across pages, whose cells have ids of their own
 * (WORD_ROTATED_CELL_BROKEN_ROW). Same-realm only: the closures
 * re-enter this acquisition's paragraph services. */
const rotatedCellReacquisitions = new WeakMap<TableLayoutInput, ReadonlyMap<string, RotatedCellAcquisition>>();

/** Let a projection of retained tables (their rows re-sliced, or an adjacent
 * group's members combined, into a new input) re-acquire their rotated cells. */
export function shareRotatedCellReacquisition(
  from: TableLayoutInput | readonly TableLayoutInput[],
  to: TableLayoutInput,
): void {
  const sources = (Array.isArray(from) ? from : [from]) as readonly TableLayoutInput[];
  const shared = new Map<string, RotatedCellAcquisition>();
  for (const source of sources) {
    rotatedCellReacquisitions.get(source)?.forEach((rotated, key) => shared.set(key, rotated));
  }
  if (shared.size > 0) rotatedCellReacquisitions.set(to, shared);
}

/**
 * A rotated cell's lines run along its final height, which the other cells,
 * the authored height and vertical merges decide: acquire the lines again at
 * that length. The cell's height requirement stays, so row heights cannot
 * change. The final length excludes the cell's collapsed rules
 * (WORD_COLLAPSED_BORDER_ROW_TRACK_FOOTPRINT). Those rules depend on the rows
 * laid out together, so a page-local fragment resolves them again.
 */
function relayoutRotatedCellLines(
  input: TableLayoutInput,
  laidOut: ReturnType<typeof layoutTable>,
  placement: Parameters<typeof layoutTable>[1],
  services: Parameters<typeof layoutTable>[2],
  rotatedOf: (cell: TableCellLayoutInput) => RotatedCellAcquisition | undefined,
  label: string,
  fieldPageOf?: (rowIndex: number) => number | undefined,
): { input: TableLayoutInput; laidOut: ReturnType<typeof layoutTable> } {
  const { layout } = laidOut;
  let ruleInsets: ReturnType<typeof tableRowRuleInsetsPt> | null = null;
  const tableBottomPt = layout.flowBounds.yPt + layout.advancePt;
  const replacements = new Map<string, Pick<TableCellLayoutInput, 'blocks' | 'verticalText'>>();
  input.rows.forEach((row, rowIndex) => row.cells.forEach((cell, cellIndex) => {
    const rotated = rotatedOf(cell);
    const laidOut = layout.rows[rowIndex]?.cells[cellIndex];
    const current = cell.verticalText;
    // A later part of a broken row holds none of the text.
    if (!rotated || !laidOut || !current || cell.blocks.length === 0) return;
    ruleInsets ??= tableRowRuleInsetsPt(input);
    const reachesTableBottom =
      laidOut.flowBounds.yPt + laidOut.flowBounds.heightPt >= tableBottomPt - ROTATED_LINE_LENGTH_EPSILON_PT;
    const finalLengthPt = Math.max(
      0,
      laidOut.flowBounds.heightPt - rotated.margins.top - rotated.margins.bottom
        - (ruleInsets.top[rowIndex] ?? 0)
        - (reachesTableBottom ? ruleInsets.bottom[input.rows.length - 1] ?? 0 : 0),
    );
    const mayShorten = row.heightRule === 'exact' || current.lineLengthPt > current.requiredLineLengthPt;
    if (
      finalLengthPt > current.lineLengthPt + ROTATED_LINE_LENGTH_EPSILON_PT
      || (mayShorten && finalLengthPt < current.lineLengthPt - ROTATED_LINE_LENGTH_EPSILON_PT)
    ) {
      const blocks = rotated.reacquire(finalLengthPt, fieldPageOf?.(rowIndex));
      replacements.set(`${rowIndex}:${cellIndex}`, {
        blocks: cell.splitRowFragment ? blocks.map((block) => (block.layout.kind === 'paragraph'
          ? { ...block, layout: paragraphInSplitRow(block.layout) } : block)) : blocks,
        verticalText: { ...current, lineLengthPt: finalLengthPt },
      });
    }
  }));
  if (replacements.size === 0) return { input, laidOut };
  const finalInput = snapshotPlainData<TableLayoutInput>({
    ...input,
    rows: input.rows.map((row, rowIndex) => ({
      ...row,
      cells: row.cells.map((cell, cellIndex) => {
        const replacement = replacements.get(`${rowIndex}:${cellIndex}`);
        return replacement ? { ...cell, ...replacement } : cell;
      }),
    })),
  }, label) as TableLayoutInput;
  return { input: finalInput, laidOut: layoutTable(finalInput, placement, services) };
}

/**
 * Lay out a page-local fragment of a retained table. A fragment's first and
 * last rows take the table's outer rules, so an exact row's rotated cell can
 * have a different line length than it had in the whole table; its lines are
 * acquired again at the fragment's length.
 */
export function layoutTableFragment(
  source: RetainedTableAcquisition,
  input: TableLayoutInput,
  placement: Parameters<typeof layoutTable>[1],
  services: Parameters<typeof layoutTable>[2],
  /** WORD_REPEATED_HEADER_ROW_FIELD_COPY: by row of `input`, the page whose
   * fields a rotated cell acquired again shows, when not its own. */
  fieldPageOf?: (rowIndex: number) => number | undefined,
): ReturnType<typeof layoutTable> {
  const laidOut = layoutTable(input, placement, services);
  const rotated = rotatedCellReacquisitions.get(source.input);
  if (!rotated) return laidOut;
  return relayoutRotatedCellLines(
    input,
    laidOut,
    placement,
    services,
    (cell) => rotated.get(sourceKey(cell.source)),
    'TableFragment.input',
    fieldPageOf,
  ).laidOut;
}

/**
 * ECMA-376 §17.4.72 cell text direction projected onto the rotated-frame
 * modes this renderer paints. tbRl and btLr rotate the whole text frame a
 * quarter turn; tbRlV additionally keeps East Asian glyphs upright (the
 * DrawingML eaVert projection). lrTbV (horizontal lines with rotated East
 * Asian glyphs) and tbLrV (vertical lines advancing left to right) are not
 * rendered rotated yet, and a cell containing a nested table keeps
 * horizontal layout because a nested table cannot be re-acquired along the
 * rotated line axis. Those cells lay out horizontally.
 */
export function verticalCellMode(
  cell: TableLayoutSource['rows'][number]['cells'][number],
): TableCellVerticalMode | undefined {
  if (cell.content.some((element) => element.type === 'table')) return undefined;
  switch (cell.textDirection) {
    case 'tbRl': return 'vert';
    case 'btLr': return 'vert270';
    case 'tbRlV': return 'eaVert';
    default: return undefined;
  }
}

/**
 * Line extent of rotated cell content at an acquired line width: each line's
 * natural placement span (independent of its alignment on that line) plus the
 * paragraph's side indents and, on the first line, a positive first-line
 * indent. The line box advance is also a minimum along the rotated
 * row axis, even when a glyph is narrower.
 * The unconstrained extent is an upper bound on the row height needed to fit
 * the rotated content; it is not the auto-row minimum.
 */
function naturalLineExtentPt(
  layouts: readonly (ParagraphLayout | TableLayout)[],
  content: TableLayoutSource['rows'][number]['cells'][number]['content'],
): number {
  let extentPt = 0;
  layouts.forEach((layout, index) => {
    if (layout.kind !== 'paragraph') {
      extentPt = Math.max(extentPt, layout.flowBounds.widthPt);
      return;
    }
    const source = content[index];
    const paragraph = source?.type === 'paragraph' ? source : undefined;
    const sideIndentsPt = Math.max(0, paragraph?.indentLeft ?? 0)
      + Math.max(0, paragraph?.indentRight ?? 0);
    layout.lines.forEach((line, lineIndex) => {
      extentPt = Math.max(extentPt, line.advancePt);
      let startPt = Number.POSITIVE_INFINITY;
      let endPt = Number.NEGATIVE_INFINITY;
      for (const placement of line.placements) {
        if (!('bounds' in placement) || !placement.bounds) continue;
        startPt = Math.min(startPt, placement.bounds.xPt);
        endPt = Math.max(endPt, placement.bounds.xPt + placement.bounds.widthPt);
      }
      if (endPt < startPt) return;
      const firstLinePt = lineIndex === 0 ? Math.max(0, paragraph?.indentFirst ?? 0) : 0;
      // ECMA-376 §17.18.44 `distribute` spreads every line, the last one too,
      // across whatever line length it is given (as `both` does to a line its
      // compatibility rules justify), so a justified span is the trial length
      // itself. The natural length removes only the expansion paragraph
      // layout recorded; natural seams such as automatic East Asian spacing
      // (WORD_EAST_ASIAN_AUTO_SPACE) stay inside it.
      const spanPt = Math.max(0, endPt - startPt - (line.justificationExpansionPt ?? 0));
      extentPt = Math.max(extentPt, spanPt + sideIndentsPt + firstLinePt);
    });
  });
  return Math.min(MAXIMUM_ROTATED_LINE_LENGTH_PT, Math.ceil(extentPt * 100) / 100);
}

/** Find the shortest rotated line axis that fits all resulting columns within
 * the physical cell width. ECMA-376 §17.4.72 rotates the text frame and
 * §17.4.80 lets auto/atLeast rows grow to fit their content. This is the line
 * length for readers outside WORD_ROTATED_CELL_AUTO_ROW_HEIGHT
 * (DocxCompatProfile.rotatedTextSizesTable).
 *
 * Most cells need only the narrowest and unconstrained acquisitions. Search
 * only when the narrowest columns overflow the cell width; bisection is
 * bounded by the existing 0.01pt line-length resolution.
 */
function fittingRotatedLineLengthPt(
  minimumPt: number,
  contentWidthPt: number,
  acquire: (lineLengthPt: number) => TableLayoutInput['rows'][number]['cells'][number]['blocks'],
  maximumPt: () => number,
): number {
  const fits = (lengthPt: number) =>
    measureTableCellBlockFlowHeightPt(acquire(lengthPt)) <= contentWidthPt + ROTATED_LINE_LENGTH_EPSILON_PT;
  if (fits(minimumPt)) return minimumPt;
  const unconstrainedPt = Math.max(minimumPt, maximumPt());
  if (!fits(unconstrainedPt)) return unconstrainedPt;
  let lowerPt = minimumPt;
  let upperPt = unconstrainedPt;
  while (upperPt - lowerPt > ROTATED_LINE_LENGTH_EPSILON_PT) {
    const middlePt = Math.floor((lowerPt + upperPt) * 50) / 100;
    if (middlePt <= lowerPt || middlePt >= upperPt) break;
    if (fits(middlePt)) upperPt = middlePt;
    else lowerPt = middlePt;
  }
  return upperPt;
}

/** WORD_ROTATED_CELL_AUTO_ROW_HEIGHT: the content height the rotated cells of an
 * auto or atLeast row ask for. Their text wraps along whatever height the row
 * has, so they need no more than the least first line of the row's cells. */
function rotatedCellHeightRequirementPt(cells: TableLayoutInput['rows'][number]['cells']): number {
  let leastLinePt = Number.POSITIVE_INFINITY;
  for (const { blocks } of cells) {
    const first = blocks[0]?.layout;
    const linePt = first?.kind === 'paragraph'
      ? first.lines[0]?.advancePt ?? first.paragraphMark?.bounds.heightPt : undefined;
    if (linePt !== undefined) leastLinePt = Math.min(leastLinePt, linePt);
  }
  return Number.isFinite(leastLinePt) ? leastLinePt : 0;
}

/** eaVert keeps East Asian clusters upright inside the rotated frame, as the
 * DrawingML vertical text boxes do (shared projection). */
function orientRotatedCellBlocks(
  layouts: readonly (ParagraphLayout | TableLayout)[],
  mode: TableCellVerticalMode,
): (ParagraphLayout | TableLayout)[] {
  if (mode !== 'eaVert') return [...layouts];
  return layouts.map((layout) => layout.kind !== 'paragraph' ? layout : {
    ...layout,
    lines: layout.lines.map((line) => ({
      ...line,
      placements: line.placements.map((placement) => placement.kind === 'text'
        ? {
            ...placement,
            paintOps: eastAsianUprightPaintOps(placement, false, uprightFrameSidewaysOffsetPt(placement)),
            ...(placement.ruby ? { ruby: uprightFrameRuby(placement) } : {}),
          }
        : placement),
    })),
  });
}


/**
 * Acquire an ordinary or nested table from final-width retained children.
 * Parser-private authored-presence and lexical facts arrive only through the
 * immutable TableFormatInput; this fold owns recursive table geometry and never
 * reaches back into parser/model metadata.
 */
export function acquireRetainedTable<State>(
  table: TableLayoutSource,
  { widthsPt: columnWidthsPt, contentInset }: RetainedTableColumns,
  contentWidthPt: number,
  outerState: State,
  source: SourceRef | readonly number[],
  dependencies: RetainedTableAcquisitionDependencies<State>,
  decision?: TableMemberDecision,
  owner: TableOwnerContext = CELL_OWNED_TABLE,
): RetainedTableAcquisition {
  const sourceRoot: SourceRef = Array.isArray(source)
    ? { story: 'body', storyInstance: 'body', path: source }
    : source as SourceRef;
  const sourcePath = sourceRoot.path;
  const sourceAt = (path: readonly number[]): SourceRef => ({
    story: sourceRoot.story,
    storyInstance: sourceRoot.storyInstance,
    path,
  });
  const services = dependencies.layoutServices(outerState);
  if (!services) throw new Error('Retained table acquisition requires layout services');
  const flowDomainId = sourceRoot.story === 'body' && sourceRoot.storyInstance === 'body'
    ? `table:${sourcePath.join('.')}`
    : `${sourceRoot.story}:${sourceRoot.storyInstance}:table:${sourcePath.join('.')}`;
  const member = decision ?? dependencies.tableDecision?.(table, contentWidthPt, outerState).logical
    ?? unmeasuredTableMemberDecision(table, dependencies.tableFormat(table));
  const format = member.source.format;
  // Cell-owner rows (table-owner-runs.ts) elect only in a promoting owner
  // context (tableRowsElectCarriers, WORD_CELL_OWNER_ROW_CONTEXT: body,
  // header and footer roots) and only when the table's effective §17.4.57
  // positioning is null — lexical tblpPr presence does not decide
  // (`word-effective-floating-table-positioning`). The paginated body and
  // header/footer story roots (production-body-layout.ts) consume the run
  // projection. Nested tables (the default owner), text box and note roots
  // and the upright block tables of vertical sections
  // (`word-vertical-section-cell-frame-stays-in-cell`) elect nothing: their
  // framePr stays an ordinary cell-paragraph fact.
  const electsOwnerRuns = format.positioning === null && tableRowsElectCarriers(owner);
  const bidiVisual = table.bidiVisual === true;
  const tableIndentPt = member.tableIndentPt;
  // ast-grep-ignore: no-plain-object-string-map -- keys are library-generated table flow ids.
  const nestedById: Record<string, RetainedTableAcquisition> = {};
  const floatingTables: NestedFloatingTableOccurrence[] = [];
  const rotatedCells: RotatedCellAcquisition[] = [];
  // WORD_TABLE_CELL_SPACING_GEOMETRY: the collapsed side rules of every cell,
  // by row and by the cell's first grid column. Spaced cells keep their own
  // boxes, so only collapsed rules straddle a cell edge. One pass over the
  // table, made only when a cell holds a nested spaced table or the table
  // keeps content clear of its rules (WORD_AUTOFIT_CONTENT_RESOLUTION,
  // WORD_FIXED_TABLE_CONTENT_INSET) or moves by half its side rule
  // (WORD_TABLE_SIDE_RULE_SHIFT); the cell that
  // opens a vertical merge, carried from row to row, owns the side rules of
  // all its rows.
  let sideRulesByRow: ReturnType<typeof tableSideRulesByRow> | undefined;
  const sideRules = () => sideRulesByRow ??= tableSideRulesByRow(table, format, columnWidthsPt.length);
  // WORD_TABLE_SIDE_RULE_SHIFT: the side rules of the first row.
  const firstRowRules = member.sideRuleShift ? [...sideRules()[0]?.values() ?? []] : [];
  const sideRuleShiftPt = (justification: string | null | undefined): number => firstRowRules.length === 0 ? 0
    : wordMode15BorderShiftPt({ justification, bidi: bidiVisual,
      leftRulePt: firstRowRules.at(bidiVisual ? -1 : 0)!.leftPt,
      rightRulePt: firstRowRules.at(bidiVisual ? 0 : -1)!.rightPt });
  const hasCellSpacing = format.rows.some((rowFormat) => rowFormat.cellSpacingPt > 0);
  const cellWidowControl = dependencies.cellWidowControl?.(outerState) !== false;
  const rows: TableLayoutInput['rows'] = table.rows.map((row, rowIndex) => {
    const rowFormat = format.rows[rowIndex];
    const headerRow = rowFormat?.repeatedHeader ?? row.isHeader === true;
    let columnStart = Math.max(0, Math.min(columnWidthsPt.length, row.gridBefore ?? 0));
    const authoredRowMargins = row.cells.map((cell, cellIndex) => rowFormat?.cells[cellIndex]?.marginsPt ?? {
      top: cell.marginTop ?? table.cellMarginTop,
      right: cell.marginRight ?? table.cellMarginRight,
      bottom: cell.marginBottom ?? table.cellMarginBottom,
      left: cell.marginLeft ?? table.cellMarginLeft,
    });
    const wordRows = dependencies.rowMinimumHoldsCellMargins?.(outerState) !== true;
    const rowMargins = wordRows ? wordRowCellMargins(authoredRowMargins) : authoredRowMargins;
    const heightRule = rowFormat?.height?.rule ?? 'auto';
    // From here on the minimum of an atLeast row holds its cell margins.
    const rowHeightPt = heightRule === 'atLeast' && rowFormat?.height?.valuePt != null
      && wordRows
      ? wordAtLeastRowMinimumPt(rowFormat.height.valuePt, rowMargins)
      : rowFormat?.height?.valuePt ?? null;
    // WORD_AUTOFIT_CONTENT_RESOLUTION: in mode 15 content keeps clear of each
    // side by the cell margin (half a point when omitted) or, if larger, by
    // half the collapsed rule on that side; the widths were resolved with
    // the same. WORD_FIXED_TABLE_CONTENT_INSET has it in fixed tables.
    const cells = row.cells.map((cell, cellIndex) => {
      const authoredMargins = rowMargins[cellIndex]!;
      const insetRules = contentInset === true || member.fixedContentInset ? sideRules()[rowIndex]?.get(columnStart) : undefined;
      const omittedPt = rowFormat?.cells[cellIndex]?.horizontalMarginsOmitted === true ? 0.5 : 0;
      const formatMargins = insetRules ? {
        ...authoredMargins,
        left: Math.max(authoredMargins.left, omittedPt, insetRules.leftPt / 2),
        right: Math.max(authoredMargins.right, omittedPt, insetRules.rightPt / 2),
      } : authoredMargins;
      const currentColumnStart = columnStart;
      const columnSpan = Math.min(
        Math.max(1, cell.colSpan),
        Math.max(0, columnWidthsPt.length - currentColumnStart),
      );
      columnStart += columnSpan;
      const cellTotalWidthPt = columnWidthsPt
        .slice(currentColumnStart, currentColumnStart + columnSpan)
        .reduce((sum, width) => sum + width, 0);
      const spacingInsets = tableCellHorizontalSpacingInsets(
        rowFormat?.cellSpacingPt ?? 0,
        currentColumnStart,
        columnSpan,
        columnWidthsPt.length,
        member.spacingGeometry !== null,
      );
      const cellBorderInsetsPt = 2 * (member.spacingGeometry?.borderPt ?? 0);
      // WORD_TABLE_CELL_SPACING_GEOMETRY: the part of each half side rule the margin leaves uncovered.
      let hostInset: Readonly<{ leftPt: number; rightPt: number }> | null | undefined;
      const hostRuleInsetPt = (nestedTable: TableLayoutSource) => {
        if (!dependencies.tableFormat(nestedTable).rows.some((nestedRow) => nestedRow.cellSpacingPt > 0)) return undefined;
        // Once per host cell, however many nested tables it holds.
        if (hostInset === undefined) {
          const rules = widestSideRulesAlongMergePt(sideRules(), rowIndex, currentColumnStart, cell.vMerge === true);
          hostInset = rules ? {
            leftPt: Math.max(0, rules.leftPt / 2 - formatMargins.left),
            rightPt: Math.max(0, rules.rightPt / 2 - formatMargins.right),
          } : null;
        }
        return hostInset ?? undefined;
      };
      const cellPath = [...sourcePath, rowIndex, cellIndex];
      const cellId = `${flowDomainId}:cell:${rowIndex}.${cellIndex}`;
      // Same grouped insets as the horizontal content width below.
      const physicalContentWidthPt = Math.max(
        0,
        cellTotalWidthPt
          - (spacingInsets.startPt + spacingInsets.endPt)
          - (formatMargins.left + formatMargins.right) - cellBorderInsetsPt,
      );
      const verticalMode = cell.vMerge === false ? undefined : verticalCellMode(cell);
      const anchorCellContentHeightPt = layoutInCellAnchorCellHeightPt(
        { rule: heightRule, valuePt: rowHeightPt }, formatMargins, cell.vMerge, verticalMode !== undefined, hasCellSpacing);
      const acquireAt = (lineWidthPt: number | undefined, fieldPageIndex?: number) => cell.vMerge === false
        ? []
        : acquireTableCellBlocks({
            cell,
            table,
            cellTotalWidthPt,
            outerState: fieldPageIndex === undefined || !dependencies.withFieldPage
              ? outerState : dependencies.withFieldPage(outerState, fieldPageIndex),
            sourcePath: cellPath,
          }, {
            // Match the grouped insets added to the intrinsic AutoFit minimum
            // (intrinsic-width.ts and table-source-acquisition.ts). Reversing
            // those groups avoids rounding an exact measured-width boundary
            // below its own minimum. This preserves the measured boundary
            // without adding a width allowance. Margin ownership is
            // ECMA-376 §17.4.41/.42. A rotated cell is re-acquired along its
            // rotated line axis instead (see verticalCellMode).
            resolveContentWidthPt: (_cell, _table, totalWidthPt) => lineWidthPt ?? Math.max(
              0,
              totalWidthPt
                - (spacingInsets.startPt + spacingInsets.endPt)
                - (formatMargins.left + formatMargins.right) - cellBorderInsetsPt,
            ),
            createCellState: (state, width, sourceCell) =>
              dependencies.createCellState(state, width, sourceCell, verticalMode, anchorCellContentHeightPt,
                rowFormat?.height?.rule === 'exact'),
            acquireParagraph: (
              cellState,
              paragraph,
              paragraphWidthPt,
              paragraphPath,
              paragraphBorderEdges,
            ) => dependencies.acquireParagraph(
              cellState,
              paragraph,
              paragraphWidthPt,
              paragraphPath,
              `${flowDomainId}:cell:${rowIndex}.${cellIndex}`,
              paragraphBorderEdges,
              undefined,
              sourceAt(paragraphPath),
            ),
            acquireNestedTable: (cellState, nestedTable, nestedContentWidthPt, nestedPath) => {
              const nestedDecision = dependencies.tableDecision?.(nestedTable, nestedContentWidthPt, cellState, hostRuleInsetPt(nestedTable));
              const nestedColumns = dependencies.resolveColumns(
                nestedTable,
                nestedContentWidthPt,
                cellState,
                nestedDecision,
              );
              const nested = acquireRetainedTable(
                nestedTable,
                nestedColumns,
                nestedContentWidthPt,
                cellState,
                sourceAt(nestedPath),
                dependencies,
                nestedDecision?.logical,
              );
              nestedById[nested.layout.id] = nested;
              const nestedFormat = dependencies.tableFormat(nestedTable);
              const effectivePositioning = nestedFormat.positioning;
              if (effectivePositioning) {
                const sourceBlockIndex = nestedPath[nestedPath.length - 1]!;
                const positioning = effectivePositioning;
                const overlap = nestedTable.overlap === 'never' ? 'never' : 'overlap';
                const acquiredTextOffsetPt = dependencies.registerFloatingTable(cellState, {
                  child: nested.layout,
                  positioning,
                  overlap,
                });
                const occurrence = {
                  hostCellId: cellId,
                  sourceBlockIndex,
                  anchorBlockIndex: nextRegularParagraphIndex(cell.content, sourceBlockIndex),
                  tableId: nested.layout.id,
                  overlap,
                  positioning,
                  ...(acquiredTextOffsetPt == null ? {} : {
                    acquiredTextOffsetPt: Object.freeze({ ...acquiredTextOffsetPt }),
                  }),
                } as const;
                floatingTables.push(occurrence);
              }
              return nested.layout;
            },
            advanceState: dependencies.advanceState,
            splitsChangedBorderBox: dependencies.splitsChangedBorderBox,
            paragraphGapFold: dependencies.paragraphGapFold,
          });
      let acquired: ReturnType<typeof acquireAt>;
      let verticalText: TableLayoutInput['rows'][number]['cells'][number]['verticalText'];
      if (verticalMode) {
        // ECMA-376 §17.4.80 (trHeight): only exact and atLeast give @val a
        // meaning; an explicit auto row ignores it and sizes to its content
        // (as the row track does, see semanticRowFloor in table.ts). The rule
        // arrives normalized; see WORD_OMITTED_ROW_HEIGHT_RULE_AT_LEAST.
        const authoredLengthPt = heightRule === 'auto' ? 0
          : Math.max(0, (rowHeightPt ?? 0) - formatMargins.top - formatMargins.bottom);
        const textSizesRow = heightRule !== 'exact' && dependencies.rotatedTextSizesTable?.(outerState) === true;
        // The row's final height is the line length (relayoutRotatedCellLines);
        // an auto row starts from unwrapped lines.
        const lineLengthPt = textSizesRow
          ? fittingRotatedLineLengthPt(
              Math.max(authoredLengthPt, naturalLineExtentPt(acquireAt(0), cell.content)),
              physicalContentWidthPt,
              (lengthPt) => cellBlocks(acquireAt(lengthPt)),
              () => naturalLineExtentPt(acquireAt(MAXIMUM_ROTATED_LINE_LENGTH_PT), cell.content),
            )
          : authoredLengthPt > 0 || heightRule === 'exact' ? authoredLengthPt : MAXIMUM_ROTATED_LINE_LENGTH_PT;
        acquired = orientRotatedCellBlocks(acquireAt(lineLengthPt), verticalMode);
        verticalText = {
          mode: verticalMode, lineLengthPt, requiredLineLengthPt: textSizesRow ? lineLengthPt : authoredLengthPt,
        };
        rotatedCells.push({
          rowIndex,
          cellIndex,
          margins: formatMargins,
          reacquire: (lengthPt, fieldPageIndex) => cellBlocks(
            orientRotatedCellBlocks(acquireAt(lengthPt, fieldPageIndex), verticalMode),
          ),
        });
      } else {
        acquired = acquireAt(undefined);
      }
      return {
        id: cellId,
        source: sourceAt(cellPath),
        columnStart: currentColumnStart,
        columnSpan,
        ...(anchorCellContentHeightPt !== 0 ? { anchorCellContentHeightPt } : {}),
        verticalMerge: cell.vMerge === true
          ? 'restart' as const
          : cell.vMerge === false ? 'continue' as const : 'none' as const,
        margins: {
          topPt: formatMargins.top,
          rightPt: formatMargins.right,
          bottomPt: formatMargins.bottom,
          leftPt: formatMargins.left,
        },
        vAlign: cell.vAlign,
        ...(cell.background ? {
          background: {
            color: cell.background.startsWith('#') ? cell.background : `#${cell.background}`,
          },
        } : {}),
        borders: retainedEdges(cell.borders),
        ...(cell.borders.tl2br || cell.borders.tr2bl ? {
          diagonalBorders: Object.freeze({
            tl2br: retainedBorder(cell.borders.tl2br ?? null),
            tr2bl: retainedBorder(cell.borders.tr2bl ?? null),
          }),
        } : {}),
        ...(verticalText ? { verticalText } : {}),
        blocks: cellBlocks(acquired),
      };
      function cellBlocks(layouts: typeof acquired) {
        return layouts.flatMap((layout, sourceBlockIndex) => {
          const sourceElement = cell.content[sourceBlockIndex];
          // ECMA-376 §17.4.57 keeps tblpPr tables at their logical source
          // position only for anchoring; they do not participate in cell flow.
          if (
            sourceElement?.type === 'table'
            && dependencies.tableFormat(sourceElement).ordinaryFlow === false
          ) return [];
          return [{
            layout,
            sourceBlockIndex,
            ...(sourceElement?.type === 'paragraph' ? {
              keepLines: sourceElement.keepLines === true,
              // §17.3.1.44: omission enables widow/orphan control.
              widowControl: sourceElement.widowControl !== false && (cellWidowControl || headerRow),
            } : {}),
            ...((layout.kind === 'paragraph' && paragraphHasPageDependency(layout))
              ? { pageDependent: true }
              : {}),
            ...(cellParagraphOwnsNoFlow(
              cell.content,
              sourceBlockIndex,
              cell.hideMark === true,
            )
              ? { ownsNoCellFlow: true }
              : {}),
          }];
        });
      }
    });
    const ownerCarrier = electsOwnerRuns
      ? leadingCellOwnerCarrier(row, sourceAt([...sourcePath, rowIndex]))
      : null;
    const leading = row.cells[0]?.content[0];
    return {
      ...(ownerCarrier ? { ownerCarrier } : {}),
      id: `${flowDomainId}:row:${rowIndex}`,
      source: sourceAt([...sourcePath, rowIndex]),
      logicalRowIndex: rowIndex,
      cantSplit: rowFormat?.cantSplit ?? row.cantSplit === true,
      ...(rowFormat?.cutsInPlace ? { cutsInPlace: true as const } : {}),
      heightPt: rowHeightPt,
      heightRule,
      cellSpacingPt: rowFormat?.cellSpacingPt ?? 0,
      ...(member.spacingGeometry ? { spacingGeometry: { borderPt: member.spacingGeometry.borderPt } } : {}),
      exceptionBorders: rowFormat?.exception?.borders
        ? retainedEdges(rowFormat.exception.borders)
        : null,
      alignment: physicalAlignment(rowFormat?.justification ?? table.jc, bidiVisual),
      // Carry one signed leading-axis translation into the sole table layout
      // algorithm. End alignment uses each row's first margin; leading alignment
      // keeps the first-row anchor even when subsequent margins differ.
      indentPt: (member.rowTranslationsPt[rowIndex] ?? tableIndentPt)
        + sideRuleShiftPt(rowFormat?.justification ?? table.jc),
      cells: heightRule === 'exact' ? cells : cells.map((cell) => cell.verticalText ? {
        ...cell,
        verticalText: {
          ...cell.verticalText,
          requiredLineLengthPt: Math.max(cell.verticalText.requiredLineLengthPt, rotatedCellHeightRequirementPt(cells)),
        },
      } : cell),
      ...(!wordRows && heightRule === 'atLeast' ? { minimumOfWholeRow: true as const } : {}),
      // `word-nested-table-header-rows-once`: the header rows of a table in
      // a table cell are ordinary rows of it.
      ...(leading?.type === 'paragraph' && leading.keepNext === true ? { keepNext: true as const } : {}),
      repeatedHeader: (owner.kind !== 'cell' || dependencies.nestedTablesRepeatHeaderRows?.(outerState) === true)
        && headerRow,
    };
  });
  const input = snapshotPlainData<TableLayoutInput>({
    kind: 'table',
    id: flowDomainId,
    source: sourceAt([...sourcePath]),
    flowDomainId,
    ordinaryFlow: format.ordinaryFlow,
    alignment: physicalAlignment(table.jc, bidiVisual),
    indentPt: tableIndentPt + sideRuleShiftPt(table.jc),
    bidiVisual,
    columnWidthsPt,
    borders: retainedEdges(table.borders),
    rows,
  }, 'RetainedTableAcquisition.input') as TableLayoutInput;
  const bounds = {
    xPt: 0,
    yPt: 0,
    widthPt: contentWidthPt,
    heightPt: 1,
  };
  const placement = {
    container: { id: flowDomainId, kind: 'tableCell' as const, bounds },
    cursor: { xPt: 0, yPt: 0 },
    availableBounds: bounds,
  };
  const rotatedByCell = new Map(rotatedCells.map((rotated) => [
    input.rows[rotated.rowIndex]!.cells[rotated.cellIndex]!,
    rotated,
  ]));
  const { input: finalInput, laidOut: { layout } } = relayoutRotatedCellLines(
    input,
    layoutTable(input, placement, services),
    placement,
    services,
    (cell) => rotatedByCell.get(cell),
    'RetainedTableAcquisition.input',
  );
  if (rotatedCells.length > 0) {
    rotatedCellReacquisitions.set(finalInput, new Map(rotatedCells.map((rotated) => [
      sourceKey(input.rows[rotated.rowIndex]!.cells[rotated.cellIndex]!.source),
      rotated,
    ])));
  }
  return Object.freeze({
    input: finalInput,
    layout,
    nestedById: Object.freeze(nestedById),
    floatingTables: snapshotPlainData(
      floatingTables,
      'RetainedTableAcquisition.floatingTables',
    ) as readonly NestedFloatingTableOccurrence[],
  });
}

/** ECMA-376 §20.4.2.3: the content height of the cell box a layoutInCell
 * anchor positions against (word-layout-in-cell-reference-box). The cell's
 * text height is not known while its own anchors are resolved, so the box is
 * the row minimum (WORD_AT_LEAST_ROW_HEIGHT_CELL_MARGINS) less the cell's top
 * and bottom margins, or 0 for an automatic row; the anchor grows it to its
 * own extent (paragraph.ts). Null where the cell has no cell box and keeps the page and
 * margin frames: an exact row, whose content height also leaves out the
 * collapsed rules resolved only once the rows are laid out together
 * (WORD_COLLAPSED_BORDER_ROW_TRACK_FOOTPRINT), a vertically merged cell,
 * whose height spans rows, a rotated cell, and a cell of a table with cell
 * spacing (§17.4.43-§17.4.45), whose content height also leaves out the
 * spacing insets that row layout resolves from the rows of each laid-out
 * fragment (table.ts rowSpacingInsets). */
function layoutInCellAnchorCellHeightPt(
  height: Readonly<{ rule: 'auto' | 'atLeast' | 'exact'; valuePt: number | null }>,
  margins: Readonly<{ top: number; bottom: number }>,
  vMerge: boolean | null | undefined,
  rotated: boolean,
  tableHasCellSpacing: boolean,
): number | null {
  if (vMerge === true || vMerge === false || rotated || tableHasCellSpacing || height.rule === 'exact') return null;
  if (height.rule === 'auto' || height.valuePt === null) return 0;
  return Math.max(0, height.valuePt - margins.top - margins.bottom);
}
