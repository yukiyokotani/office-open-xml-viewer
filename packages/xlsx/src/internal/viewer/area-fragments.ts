import type { Worksheet } from '../../types.js';
import { HEADER_W, HEADER_H, getGridGeometryForWorksheet } from '../../renderer.js';
import { MAX_WORKSHEET_COL, MAX_WORKSHEET_ROW } from '../grid-geometry.js';

export type CellRect = { x: number; y: number; w: number; h: number };
export interface CellBounds { top: number; left: number; bottom: number; right: number }

/** The bands of one axis that the frozen or the scrolling part shows, and
 * where it is, along the axis of the sheet (before an RTL mirror). */
export interface AxisPane { first: number; last: number; start: number; end: number }
export interface VisiblePanes { xPanes: AxisPane[]; yPanes: AxisPane[] }

/** The frozen and scrolling panes of a viewport of `width` by `height`. With
 * the `offset` that the grid is scrolled by, an axis that is not scrolled has one
 * pane, as nothing is hidden where the frozen part ends. */
export function visiblePanes(
  ws: Worksheet, scale: number, width: number, height: number, offset?: { x: number; y: number },
): VisiblePanes {
  const sp = (px: number) => Math.round(px * scale);
  const headerW = sp(HEADER_W);
  const headerH = sp(HEADER_H);
  const geometry = getGridGeometryForWorksheet(ws);
  // Match renderViewport's physical freeze materialization. A legal freeze
  // count may cover the full sheet; it must never create million-row overlay
  // geometry when only a handful of bands can reach this viewport.
  const effective = geometry.effectiveFrozenBands({
    scale, width, height, headerWidth: HEADER_W, headerHeight: HEADER_H,
    rows: offset?.y === 0 ? 0 : ws.freezeRows ?? 0, cols: offset?.x === 0 ? 0 : ws.freezeCols ?? 0,
  });
  const axes = geometry.axesAtScale(scale);
  const panes = (frozen: number, max: number, header: number, frozenSize: number, end: number): AxisPane[] => {
    if (frozen === 0) return [{ first: 1, last: max, start: header, end }];
    const seam = Math.min(end, header + frozenSize);
    return [{ first: 1, last: frozen, start: header, end: seam }, { first: frozen + 1, last: max, start: seam, end }];
  };
  const shown = (pane: AxisPane) => pane.end > pane.start;
  return {
    xPanes: panes(effective.cols, MAX_WORKSHEET_COL, headerW, axes.col.offsetOf(effective.cols + 1), width).filter(shown),
    yPanes: panes(effective.rows, MAX_WORKSHEET_ROW, headerH, axes.row.offsetOf(effective.rows + 1), height).filter(shown),
  };
}

/** What one pair of panes shows of some cells: `x` to `x2` and `y` to `y2`,
 * with the sides that are an edge of the cells rather than of the pane. */
export interface AreaFragment {
  x: number; y: number; x2: number; y2: number;
  top: boolean; bottom: boolean; left: boolean; right: boolean;
  xPane: AxisPane; yPane: AxisPane;
}

/** The visible parts of the cells `bounds`, at most one for each pair of panes. */
export function areaFragments(
  bounds: CellBounds, { xPanes, yPanes }: VisiblePanes, cellRect: (row: number, col: number) => CellRect | null,
): AreaFragment[] {
  return yPanes.flatMap((yPane) => xPanes.flatMap((xPane): AreaFragment[] => {
    const top = Math.max(bounds.top, yPane.first);
    const bottom = Math.min(bounds.bottom, yPane.last);
    const left = Math.max(bounds.left, xPane.first);
    const right = Math.min(bounds.right, xPane.last);
    if (top > bottom || left > right) return [];
    const from = cellRect(top, left);
    const to = cellRect(bottom, right);
    if (!from || !to) return [];
    const x = Math.max(from.x, xPane.start);
    const y = Math.max(from.y, yPane.start);
    const x2 = Math.min(to.x + to.w, xPane.end);
    const y2 = Math.min(to.y + to.h, yPane.end);
    return x2 <= x || y2 <= y ? [] : [{
      x, y, x2, y2, xPane, yPane,
      top: top === bounds.top && from.y >= yPane.start,
      bottom: bottom === bounds.bottom && to.y + to.h <= yPane.end,
      left: left === bounds.left && from.x >= xPane.start,
      right: right === bounds.right && to.x + to.w <= xPane.end,
    }];
  }));
}
