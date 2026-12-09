import type { PointPt, TableCellBlockLayout, TableCellLayout } from './types.js';

/**
 * Where a block of an unrotated table cell is placed, in the coordinates of
 * the table that holds the cell: its flowBounds origin moves to this point.
 * Paragraphs are normalized to the cell content origin; a nested table's own
 * flowBounds additionally keep its jc/tblInd placement within that band, so
 * its space is translated by the content origin without erasing that local
 * offset. The one placement layout projections use (page-layers.ts,
 * text-index.ts, body-paginator.ts); canvas-table.ts paints the same.
 */
export function tableCellBlockPlacement(cell: TableCellLayout, block: TableCellBlockLayout): PointPt {
  return {
    xPt: cell.contentBounds.xPt + (block.layout.kind === 'table' ? block.layout.flowBounds.xPt : 0),
    yPt: cell.flowBounds.yPt + block.offsetPt + (block.layout.kind === 'table' ? block.layout.flowBounds.yPt : 0),
  };
}
