import { pageGridGapPt } from './line-compatibility.js';
import { authoredParagraphSpacing, paragraphGapPt, paragraphGapFoldOf } from './paragraph-spacing.js';
import { shareRotatedCellReacquisition, type RetainedTableAcquisition } from './table-acquisition.js';
import { layoutTable, mergeEndRow, placeTableRows } from './table.js';
import type { TableFragmentCursor } from './table-pagination.js';
import type {
  LayoutServices,
  ParagraphLayout,
  TableCellBlockInput,
  TableCellLayoutInput,
  TableLayoutInput,
  TableRowLayoutInput,
} from './types.js';

/** A page with a line grid (LIBREOFFICE_PAGE_GRID_START). */
export interface TablePageGrid {
  readonly pitchPt: number;
  /** From the top of the page's body to the fragment's first row. */
  readonly startPt: number;
  /** Height of the page's body from there on. */
  readonly roomPt: number;
}

type NestedOnGrid = (table: RetainedTableAcquisition, startPt: number) => RetainedTableAcquisition;

type CellCursor = TableFragmentCursor['cells'][number];

/** The part of a paragraph an earlier page left. */
function paragraphLeft(layout: ParagraphLayout, lineStart: number): ParagraphLayout {
  const last = layout.lines.at(-1)!.bounds;
  return {
    ...layout,
    advancePt: last.yPt + last.heightPt - layout.lines[lineStart]!.bounds.yPt + layout.spacing.afterPt,
    spacing: { ...layout.spacing, beforePt: 0, borderBeforePt: 0, startPitchPt: undefined },
  };
}

/** The blocks of a cell, moved down to the page's grid, for the offset below
 * the top of the page's body at which the cell's content starts. */
function cellBlocksOnPageGrid(
  blocks: readonly TableCellBlockInput[],
  topPt: number,
  pitchPt: number,
  nested: (block: TableCellBlockInput, startPt: number) => TableCellBlockInput,
): readonly TableCellBlockInput[] {
  let endPt = topPt;
  let previous: ParagraphLayout | null = null;
  let previousAfterPt = 0;
  return blocks.map((block) => {
    const { layout } = block;
    if (block.ownsNoCellFlow) return block;
    if (layout.kind === 'table') {
      if (previous) endPt += previousAfterPt;
      const gridGapPt = pageGridGapPt(endPt, pitchPt);
      const placed = nested(block, endPt + gridGapPt);
      endPt += gridGapPt + placed.layout.advancePt;
      previous = null;
      previousAfterPt = 0;
      return gridGapPt > 0 ? { ...placed, gridGapPt } : placed;
    }
    const { startPitchPt, borderBeforePt = 0 } = layout.spacing;
    const { beforePt, afterPt } = authoredParagraphSpacing(layout.spacing);
    endPt += previous ? paragraphGapPt(previous, layout, previousAfterPt, beforePt, paragraphGapFoldOf(layout)) : beforePt;
    const gridGapPt = startPitchPt === undefined ? 0 : pageGridGapPt(endPt + borderBeforePt, startPitchPt);
    endPt += gridGapPt + Math.max(0, layout.advancePt - beforePt - afterPt);
    previous = layout;
    previousAfterPt = afterPt;
    return gridGapPt > 0 ? { ...block, gridGapPt } : block;
  });
}

/** `rows` of `table` on the page's grid; `cursors` tells where the cells of
 * row `continuedIndex` go on. */
function rowsOnPageGrid(
  table: TableLayoutInput,
  rows: readonly TableRowLayoutInput[],
  grid: Pick<TablePageGrid, 'pitchPt' | 'startPt'>,
  nestedById: Record<string, RetainedTableAcquisition>,
  nestedOnGrid: NestedOnGrid,
  continuedIndex = -1,
  cursors: readonly CellCursor[] = [],
) {
  const onGrid = (cell: TableCellLayoutInput, blocks: readonly TableCellBlockInput[], offsetPt: number) => (
    cellBlocksOnPageGrid(blocks, grid.startPt + offsetPt + cell.margins.topPt, grid.pitchPt, (block, startPt) => {
      const nested = nestedById[block.layout.id];
      if (!nested) return block;
      const placed = nestedOnGrid(nested, startPt);
      nestedById[block.layout.id] = placed;
      return { ...block, layout: placed.layout };
    }));
  const moved = (cell: TableCellLayoutInput) => !cell.verticalText && cell.verticalMerge !== 'continue';
  return placeTableRows(table, rows, (row, offsetPt) => {
    if (row !== rows[continuedIndex]) {
      return { row: { ...row, cells: row.cells.map((cell) => (moved(cell)
        ? { ...cell, blocks: onGrid(cell, cell.blocks, offsetPt) } : cell)) } };
    }
    const left = row.cells.map((cell, index) => {
      const from = cursors[index];
      const blocks = cell.blocks.slice(from?.blockIndex ?? 0);
      const [first] = blocks;
      if (first?.layout.kind === 'paragraph' && from && from.paragraphLineStart > 0) {
        blocks[0] = { ...first, layout: paragraphLeft(first.layout, from.paragraphLineStart) };
      }
      // A nested table that goes on keeps the rest of its cell as it is: its
      // height on this page is not known here.
      return { ...cell, blocks: from?.nestedCursor || !moved(cell) ? blocks : onGrid(cell, blocks, offsetPt) };
    });
    return {
      left: { ...row, heightRule: 'auto', heightPt: null, cells: left },
      row: { ...row, cells: row.cells.map((cell, index) => {
        const skipped = cell.blocks.length - left[index]!.blocks.length;
        return { ...cell, blocks: cell.blocks.map((block, at) => {
          const placed = left[index]!.blocks[at - skipped];
          return !placed || (at === skipped && (cursors[index]?.paragraphLineStart ?? 0) > 0) ? block : placed;
        }) };
      }) },
    };
  });
}

function nestedTableOnPageGrid(
  table: RetainedTableAcquisition,
  grid: Pick<TablePageGrid, 'pitchPt' | 'startPt'>,
  services: LayoutServices,
): RetainedTableAcquisition {
  // ast-grep-ignore: no-plain-object-string-map -- keys are library-generated table flow ids.
  const nestedById: Record<string, RetainedTableAcquisition> = { ...table.nestedById };
  const { rows } = rowsOnPageGrid(table.input, table.input.rows, grid, nestedById,
    (nested, startPt) => nestedTableOnPageGrid(nested, { ...grid, startPt }, services));
  const input: TableLayoutInput = { ...table.input, rows };
  shareRotatedCellReacquisition(table.input, input);
  const { flowBounds } = table.layout;
  const bounds = { ...flowBounds, heightPt: 1 };
  const { layout } = layoutTable(input, {
    container: { id: input.id, kind: 'tableCell', bounds },
    cursor: { xPt: flowBounds.xPt, yPt: flowBounds.yPt },
    availableBounds: bounds,
  }, services);
  return Object.freeze({ ...table, input, layout, nestedById: Object.freeze(nestedById) });
}

const latestOnPageGrid = new WeakMap<RetainedTableAcquisition, Readonly<{ key: string; table: RetainedTableAcquisition }>>();

/**
 * LIBREOFFICE_PAGE_GRID_START: a body table as the page takes it from
 * `cursor` on: the text of its cells and the tables nested in them moved down
 * to the grid of that page, with the row heights this gives. Only the rows
 * the page can hold are placed; the next page places those it takes itself.
 */
export function tableOnPageGrid(
  table: RetainedTableAcquisition,
  cursor: TableFragmentCursor,
  headerCount: number,
  grid: TablePageGrid,
  services: LayoutServices,
): RetainedTableAcquisition {
  const { headerPages: _headerPages, ...position } = cursor;
  const key = JSON.stringify([position, grid]);
  const latest = latestOnPageGrid.get(table);
  if (latest?.key === key) return latest.table;
  const { rows } = table.input;
  const first = cursor.rowIndex;
  const headers = first >= headerCount && !cursor.omitHeaderOnce ? headerCount : 0;
  // The grid only adds height, so the page holds no row past these.
  let end = first;
  let heightPt = 0;
  while (end < rows.length && heightPt <= grid.roomPt) {
    heightPt += end === first && cursor.cells.length > 0 ? 0 : table.layout.rows[end]!.heightPt;
    end += 1;
  }
  for (let index = first; index < end; index += 1) for (const cell of rows[index]!.cells) {
    if (cell.verticalMerge === 'restart') {
      end = Math.max(end, mergeEndRow(rows, index, cell.columnStart, cell.columnSpan) + 1);
    }
  }
  const indices = [...Array(headers).keys(), ...Array.from({ length: end - first }, (_, index) => first + index)];
  // ast-grep-ignore: no-plain-object-string-map -- keys are library-generated table flow ids.
  const nestedById: Record<string, RetainedTableAcquisition> = { ...table.nestedById };
  const placed = rowsOnPageGrid(table.input, indices.map((index) => rows[index]!), grid, nestedById,
    (nested, startPt) => nestedTableOnPageGrid(nested, { pitchPt: grid.pitchPt, startPt }, services),
    cursor.cells.length > 0 ? headers : undefined, cursor.cells);
  const pageRows = [...rows];
  const layoutRows = [...table.layout.rows];
  indices.forEach((rowIndex, index) => {
    pageRows[rowIndex] = placed.rows[index]!;
    if (rowIndex === first && cursor.cells.length > 0) return;
    layoutRows[rowIndex] = {
      ...layoutRows[rowIndex]!,
      heightPt: placed.heights[index]!,
      advancePt: placed.heights[index]!,
      contentHeightPt: placed.contentHeights[index]!,
    };
  });
  const input: TableLayoutInput = { ...table.input, rows: pageRows };
  shareRotatedCellReacquisition(table.input, input);
  const advancePt = layoutRows.reduce((sum, row) => sum + row.heightPt, 0);
  const result: RetainedTableAcquisition = Object.freeze({
    ...table,
    input,
    layout: { ...table.layout, rows: layoutRows, advancePt, flowBounds: { ...table.layout.flowBounds, heightPt: advancePt } },
    nestedById: Object.freeze(nestedById),
  });
  latestOnPageGrid.set(table, { key, table: result });
  return result;
}
