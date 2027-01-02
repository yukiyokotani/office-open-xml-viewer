/** Off-screen cells whose text reaches into the viewport through empty neighbours. */
import { effectiveCellStyleIndex } from '../internal/cell-style.js';
import type { CjkLang } from '@silurus/ooxml-core';
import type { StructuredCellFormat } from '../pivot-style.js';
import type { Worksheet, Styles, Cell, MergeCell } from '../types.js';
import {
  formatCellValueWithColor, indexStyleNumFmts, type StyleNumFmtIndex,
} from '../number-format.js';
import { MAX_WORKSHEET_COL } from '../internal/grid-geometry.js';
import type { SheetAxis } from '../internal/grid-axis-geometry.js';
import type { RenderContext } from './context.js';
import { buildFont, cellIndentPx, cellInsets } from './cell-fonts.js';
import {
  cellSymbolPaint, symbolRichRuns, richRunSegments, cellBreaksLines, unwrappedLineText,
  paintedCellRuns, generalHorizontalAlignment,
} from './cell-text.js';
import { cellIconPad } from './conditional-format-visuals.js';
import { resolveXf } from './cell-xf.js';

export interface OverflowColumnOverscan {
  startCol: number;
  endCol: number;
  anchorKeys: Set<string>;
}

// Paint walks only materialized (non-hidden) column bands, so a value in a
// hidden column neither paints nor blocks a neighbour's spill. The overscan
// search skips hidden columns the same way. A row's visible value columns
// depend only on the (memoized, per-scale) axis, so they are filtered once per
// row and axis and only when the nearest value is actually hidden.
const visibleValueColsByAxis = new WeakMap<
  SheetAxis,
  WeakMap<readonly number[], readonly number[]>
>();

function visibleValueCols(
  cols: readonly number[],
  colAxis: SheetAxis,
): readonly number[] {
  let byRow = visibleValueColsByAxis.get(colAxis);
  if (!byRow) {
    byRow = new WeakMap();
    visibleValueColsByAxis.set(colAxis, byRow);
  }
  let visible = byRow.get(cols);
  if (!visible) {
    visible = cols.filter((col) => colAxis.sizeOf(col) > 0);
    byRow.set(cols, visible);
  }
  return visible;
}

function precedingIndex(cols: readonly number[], boundary: number): number {
  let low = 0;
  let high = cols.length;
  while (low < high) {
    const middle = (low + high) >> 1;
    if (cols[middle] < boundary) low = middle + 1;
    else high = middle;
  }
  return low - 1;
}

function followingIndex(cols: readonly number[], boundary: number): number {
  let low = 0;
  let high = cols.length;
  while (low < high) {
    const middle = (low + high) >> 1;
    if (cols[middle] <= boundary) low = middle + 1;
    else high = middle;
  }
  return low;
}

function precedingColumn(
  cols: readonly number[],
  boundary: number,
  colAxis: SheetAxis,
): number | undefined {
  const nearest = cols[precedingIndex(cols, boundary)];
  if (nearest == null || colAxis.sizeOf(nearest) > 0) return nearest;
  const visible = visibleValueCols(cols, colAxis);
  return visible[precedingIndex(visible, boundary)];
}

function followingColumn(
  cols: readonly number[],
  boundary: number,
  colAxis: SheetAxis,
): number | undefined {
  const nearest = cols[followingIndex(cols, boundary)];
  if (nearest == null || colAxis.sizeOf(nearest) > 0) return nearest;
  const visible = visibleValueCols(cols, colAxis);
  return visible[followingIndex(visible, boundary)];
}

/** The merges that lie across each of `rows`, which ascend. */
function mergesByRow(merges: readonly MergeCell[], rows: readonly number[]): Map<number, MergeCell[]> {
  const byRow = new Map<number, MergeCell[]>();
  for (const merge of merges) {
    for (let at = followingIndex(rows, merge.top - 1); at < rows.length && rows[at] <= merge.bottom; at++) {
      const own = byRow.get(rows[at]);
      if (own) own.push(merge);
      else byRow.set(rows[at], [merge]);
    }
  }
  return byRow;
}

function mergeBlocksOverflow(
  merges: readonly MergeCell[] | undefined,
  left: number,
  right: number,
  colAxis: SheetAxis,
): boolean {
  return (merges ?? []).some((merge) => {
    const first = Math.max(left, merge.left);
    const last = Math.min(right, merge.right);
    // A merge blocks only where it covers a visible column.
    return first <= last && colAxis.offsetOf(last + 1) > colAxis.offsetOf(first);
  });
}

/**
 * Find off-screen text anchors whose authored, unwrapped display text still
 * intersects the visible column band.
 *
 * OOXML stores alignment and wrapping (§18.8.1), but Excel's spill into empty
 * neighbours is a paint-time behavior. Virtualization must therefore cull by
 * the resulting text paint bounds rather than by the value cell's bounds. We
 * inspect only the nearest non-empty cell on each side of each visible row:
 * any earlier cell is necessarily blocked by that nearer value. A candidate is
 * admitted only when its measured overflow crosses the sheet-space viewport
 * boundary, so this does not introduce an arbitrary overscan column count.
 *
 * The band is one pane's column band. Excel paints each freeze pane as its own
 * window onto the sheet (observed in Excel 16.114 with frozen columns, both
 * unscrolled and scrolled): the frozen pane shows columns 1..xSplit at their
 * sheet offsets, the scrollable pane shows the sheet from its first scrolled
 * column, and in each pane a value spills through empty neighbours in that
 * pane's sheet coordinates regardless of which side of the freeze line the
 * value lies on. A frozen-column value therefore continues into the
 * scrollable pane (and moves with its scroll), and a right-aligned or centred
 * value right of the freeze line spills into the frozen pane, even after its
 * own column has scrolled out of view.
 */
export function virtualizedTextOverflowOverscan(
  ctx: CanvasRenderingContext2D,
  worksheet: Worksheet,
  styles: Styles,
  cellMap: Map<string, Cell>,
  nonEmptyColsByRow: Map<number, readonly number[]>,
  cfOf: RenderContext['cfOf'],
  structuredStyleMap: Map<string, StructuredCellFormat>,
  mergeAnchorMap: { has(key: string): boolean },
  colAxis: SheetAxis,
  rowAxis: SheetAxis,
  /** Ascending. */
  rowIndices: readonly number[],
  visibleStartCol: number,
  visibleEndCol: number,
  cs: number,
  rtl: boolean,
  cjkFallback?: CjkLang,
  regionalFormat?: string,
  /** Width of the `centerContinuous` selection that a cell begins. Only a printed
   *  page regards it. */
  selectionWidth?: (row: number, col: number) => number,
): OverflowColumnOverscan {
  let startCol = visibleStartCol;
  let endCol = visibleEndCol;
  // One numFmt index, built at the first formatted cell, for the rest of
  // this pass (`styles` is library-owned parsed data; see indexStyleNumFmts).
  let numFmtIndex: StyleNumFmtIndex | undefined;
  const anchorKeys = new Set<string>();
  let merges: Map<number, MergeCell[]> | undefined;
  const mergesOf = (row: number) => (merges ??= mergesByRow(worksheet.mergeCells ?? [], rowIndices)).get(row);

  const reaches = (
    row: number,
    col: number,
    logicalDirection: 'lower' | 'higher',
    distanceToViewport: number,
  ): boolean => {
    const key = `${row}:${col}`;
    const cell = cellMap.get(key);
    if (!cell || cell.value.type === 'empty' || mergeAnchorMap.has(key)) return false;

    // Resolve the style exactly as paint does (a cell without its own `s`
    // inherits the column style, §18.3.1.13).
    const { font, xf } = resolveXf(styles, effectiveCellStyleIndex(worksheet, cell, col));
    const cf = cfOf(row, col);
    const formatted = formatCellValueWithColor(cell, styles, cf.numFmt, worksheet.date1904, numFmtIndex ??= indexStyleNumFmts(styles.numFmts), regionalFormat);
    // Only a value of one line spills (unwrappedLineText), as paint draws it.
    const text = unwrappedLineText(formatted.text);
    if (
      !formatted.text ||
      (text === '0' && worksheet.showZeros === false) ||
      cell.value.type === 'number' ||
      cellBreaksLines(cell, xf) ||
      !!xf.textRotation
    ) return false;

    const styleFormat = structuredStyleMap.get(key);
    const effectiveBold = cf.fontBold ?? (font.bold || !!styleFormat?.bold);
    const effectiveItalic = cf.fontItalic ?? (font.italic || !!styleFormat?.italic);
    const effectiveFont = (effectiveBold !== font.bold || effectiveItalic !== font.italic)
      ? { ...font, bold: effectiveBold, italic: effectiveItalic }
      : font;
    const painted = cellSymbolPaint(ctx, effectiveFont, text, cs, cjkFallback);
    ctx.font = buildFont(ctx, painted.font, cs, cjkFallback, painted.text);

    const alignH = xf.alignH ?? generalHorizontalAlignment(cell.value.type);
    const paddingX = 3;
    const indent = cellInsets(ctx, xf, alignH, cellIndentPx(ctx, worksheet, xf, cs), formatted);
    const cellW = colAxis.sizeOf(col);
    const cellH = rowAxis.sizeOf(row);
    const iconPad = cellIconPad(cf.iconSet, font.size, cs);
    const leftPad = paddingX + indent.left + iconPad;
    const symbolRuns = symbolRichRuns(ctx, paintedCellRuns(cell, false), effectiveFont, cs, cjkFallback, painted);
    const textPx = (symbolRuns
      ? richRunSegments(ctx, symbolRuns, effectiveFont, cs, cjkFallback).reduce((sum, seg) => sum + seg.width, 0)
      : ctx.measureText(painted.text).width) + leftPad + paddingX + indent.right;
    const beyondCell = selectionWidth && alignH === 'centerContinuous' ? selectionWidth(row, col) - cellW : 0;
    const overflow = Math.max(0, textPx - cellW - beyondCell);
    if (overflow <= 0) return false;

    const physicalDirection = rtl
      ? (logicalDirection === 'higher' ? 'left' : 'right')
      : (logicalDirection === 'higher' ? 'right' : 'left');
    const extension = alignH === 'center' || alignH === 'centerContinuous'
      ? overflow / 2
      : (physicalDirection === 'left' ? alignH === 'right' : alignH !== 'right')
        ? overflow
        : 0;
    return extension > distanceToViewport - (logicalDirection === 'higher' ? beyondCell : 0);
  };

  for (const row of rowIndices) {
    const nonEmptyCols = nonEmptyColsByRow.get(row);
    if (!nonEmptyCols) continue;

    const before = precedingColumn(nonEmptyCols, visibleStartCol, colAxis);
    const visibleStartCell = cellMap.get(`${row}:${visibleStartCol}`);
    if (
      before != null &&
      (!visibleStartCell || visibleStartCell.value.type === 'empty') &&
      !mergeBlocksOverflow(mergesOf(row), before + 1, visibleStartCol, colAxis) &&
      reaches(
        row,
        before,
        'higher',
        colAxis.offsetOf(visibleStartCol) - colAxis.offsetOf(before + 1),
      )
    ) {
      startCol = Math.min(startCol, before);
      anchorKeys.add(`${row}:${before}`);
    }

    const after = followingColumn(nonEmptyCols, visibleEndCol, colAxis);
    const visibleEndCell = cellMap.get(`${row}:${visibleEndCol}`);
    if (
      after != null &&
      after <= MAX_WORKSHEET_COL &&
      (!visibleEndCell || visibleEndCell.value.type === 'empty') &&
      !mergeBlocksOverflow(mergesOf(row), visibleEndCol, after - 1, colAxis) &&
      reaches(
        row,
        after,
        'lower',
        colAxis.offsetOf(after) - colAxis.offsetOf(visibleEndCol + 1),
      )
    ) {
      endCol = Math.max(endCol, after);
      anchorKeys.add(`${row}:${after}`);
    }
  }

  return { startCol, endCol, anchorKeys };
}
