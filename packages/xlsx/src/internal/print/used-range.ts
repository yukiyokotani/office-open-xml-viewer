import type { Cell, MergeCell, Row, Styles, Worksheet } from '../../types.js';
import { cellXfAt } from '../cell-style.js';
import { resolveCellAnchorRect, type CellAnchorSizeFacts } from '../cell-anchor-geometry.js';
import { MAX_WORKSHEET_COL, MAX_WORKSHEET_ROW } from '../grid-geometry.js';
import type { DotAxis } from './dot-axis.js';

export interface UsedRange {
  /** 0 if the sheet has nothing to print. */
  readonly lastRow: number;
  readonly lastCol: number;
}

/** The part of a sheet that prints without a print area: from A1 to the last row
 *  and column with something to show. Number formats, bold type, and the styles
 *  and sizes of rows and columns show nothing by themselves.
 *
 *  @param textReach last column that the text of a cell reaches
 *  @param axes sizes in CSS pixels, for drawings that are not tied to an end cell */
export function usedRange(
  worksheet: Worksheet,
  styles: Styles,
  textReach: ((cell: Cell, row: Row) => number | undefined) | undefined,
  axes: () => { readonly rows: DotAxis; readonly cols: DotAxis },
): UsedRange {
  let lastRow = 0;
  let lastCol = 0;
  const reach = (row: number, col: number): void => {
    lastRow = Math.max(lastRow, Math.min(row, MAX_WORKSHEET_ROW));
    lastCol = Math.max(lastCol, Math.min(col, MAX_WORKSHEET_COL));
  };
  const visible = stylesThatShow(styles);
  const merges = new Map(worksheet.mergeCells.map((merge) => [cellKey(merge.top, merge.left), merge]));
  for (const row of worksheet.rows) {
    for (const cell of row.cells) {
      const hasValue = cell.value.type !== 'empty' || cell.formula !== undefined;
      if (!hasValue && !visible(cell)) continue;
      reach(row.index, cell.col);
      if (!hasValue) continue;
      const merge = merges.size > 0 ? merges.get(cellKey(row.index, cell.col)) : undefined;
      if (merge) reach(...mergeReach(merge));
      else if (cell.value.type === 'text') reach(row.index, textReach?.(cell, row) ?? 0);
    }
  }
  const drawings: readonly CellAnchorSizeFacts[] = [
    ...worksheet.images, ...worksheet.charts, ...(worksheet.shapeGroups ?? []), ...(worksheet.slicers ?? []),
  ];
  for (const drawing of drawings) {
    reach(drawing.fromRow + 1, drawing.fromCol + 1);
    if (!isSized(drawing)) {
      reach(drawing.toRow + 1, drawing.toCol + 1);
      continue;
    }
    const { rows, cols } = axes();
    const rect = resolveCellAnchorRect(drawing, cols, rows, 1);
    if (rect.width > 0 && rect.height > 0) {
      reach(rows.indexAt(rect.y + rect.height), cols.indexAt(rect.x + rect.width));
    }
  }
  return { lastRow, lastCol };
}

/** Whether the end of a drawing is a distance from its start and not a cell. A
 *  chart carries no tag; a size is then in the offsets of two equal markers. */
function isSized({ anchorTag, fromRow, fromCol, toRow, toCol }: CellAnchorSizeFacts): boolean {
  return anchorTag ? anchorTag !== 'twoCellAnchor' : fromRow === toRow && fromCol === toCol;
}

/** Preliminary: last row and column of a merged cell with a value. One that runs to
 *  the end of the sheet adds nothing there, as with a whole row or column. */
function mergeReach({ top, left, bottom, right }: MergeCell): [row: number, col: number] {
  return [bottom < MAX_WORKSHEET_ROW ? bottom : top, right < MAX_WORKSHEET_COL ? right : left];
}

function cellKey(row: number, col: number): number {
  return row * (MAX_WORKSHEET_COL + 1) + col;
}

/** Whether an empty cell shows something: its own fill or border.
 *  Preliminary: those of a table style do not count. */
function stylesThatShow(styles: Styles): (cell: Cell) => boolean {
  const known = new Map<number, boolean>();
  return (cell) => {
    const index = cell.styleIndex ?? 0;
    let shows = known.get(index);
    if (shows === undefined) {
      const xf = cellXfAt(styles, index);
      const fill = xf && styles.fills[xf.fillId];
      const border = xf && styles.borders[xf.borderId];
      shows = (fill !== undefined && (fill.patternType !== 'none' || !!fill.gradient))
        || (border !== undefined && [
          border.left, border.right, border.top, border.bottom, border.diagonalUp, border.diagonalDown,
        ].some((edge) => edge && edge.style !== 'none'));
      known.set(index, shows);
    }
    return shows;
  };
}
