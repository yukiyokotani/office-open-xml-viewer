import type { MergeCell } from '../types.js';
import { MAX_WORKSHEET_COL, MAX_WORKSHEET_ROW } from './grid-geometry.js';

export interface CellBounds { top: number; left: number; bottom: number; right: number }

/** A merged cell, or the smallest range around those below it. */
interface Node extends CellBounds { below?: readonly [Node, Node] }

const indexes = new WeakMap<readonly MergeCell[], Node | null>();

/** The merged cells of a sheet as a tree of ranges, made at the first use. Cells
 *  that are near each other are near in the tree: sorted into as many strips
 *  across the sheet as each strip has cells. */
function indexOf(merges: readonly MergeCell[] | undefined): Node | null {
  if (!merges?.length) return null;
  let root = indexes.get(merges);
  if (root === undefined) {
    const byColumn = merges.filter((merge) => merge.bottom >= merge.top && merge.right >= merge.left)
      .sort((a, b) => a.left - b.left);
    const size = Math.ceil(Math.sqrt(byColumn.length));
    const sorted: Node[] = [];
    for (let start = 0; start < byColumn.length; start += size) {
      for (const merge of byColumn.slice(start, start + size).sort((a, b) => a.top - b.top)) sorted.push(merge);
    }
    const build = (from: number, to: number): Node => {
      if (to - from === 1) return sorted[from];
      const middle = (from + to) >> 1;
      const a = build(from, middle);
      const b = build(middle, to);
      return {
        top: Math.min(a.top, b.top), left: Math.min(a.left, b.left),
        bottom: Math.max(a.bottom, b.bottom), right: Math.max(a.right, b.right), below: [a, b],
      };
    };
    root = sorted.length > 0 ? build(0, sorted.length) : null;
    indexes.set(merges, root);
  }
  return root;
}

/** The cells of `area` with every merged cell that they touch, which the grid
 *  shows as one, also through another merged cell. Whole rows and columns stay
 *  as they are, as Excel selects them. Only merged cells at the edge of the
 *  area cost anything, so that a drag can ask at each move. */
export function withMergedCells(area: CellBounds, merges: readonly MergeCell[] | undefined): CellBounds {
  const { top, left, bottom, right } = area;
  const out = { top, left, bottom, right };
  const root = indexOf(merges);
  if (!root || (left === 1 && right === MAX_WORKSHEET_COL) || (top === 1 && bottom === MAX_WORKSHEET_ROW)) return out;
  let grown = true;
  const visit = (node: Node): void => {
    if (node.top > out.bottom || node.bottom < out.top || node.left > out.right || node.right < out.left
      || (node.top >= out.top && node.bottom <= out.bottom && node.left >= out.left && node.right <= out.right)) return;
    if (node.below) return node.below.forEach(visit);
    out.top = Math.min(out.top, node.top);
    out.left = Math.min(out.left, node.left);
    out.bottom = Math.max(out.bottom, node.bottom);
    out.right = Math.max(out.right, node.right);
    grown = true;
  };
  while (grown) {
    grown = false;
    visit(root);
  }
  return out;
}

/** The merged cell that holds a cell, or the cell alone. */
export function mergedCellAt(row: number, col: number, merges: readonly MergeCell[] | undefined): CellBounds {
  return withMergedCells({ top: row, left: col, bottom: row, right: col }, merges);
}

/** What a map keyed by `"row:col"` holds for a cell: that of the first cell of
 *  the merged one it is in, or its own. */
export function valueOfMergedCell<T>(
  values: ReadonlyMap<string, T>, { row, col }: { row: number; col: number }, merges: readonly CellBounds[] | undefined,
): T | undefined {
  if (values.size === 0) return undefined;
  const { top, left } = mergedCellAt(row, col, merges);
  return values.get(`${top}:${left}`) ?? values.get(`${row}:${col}`);
}
