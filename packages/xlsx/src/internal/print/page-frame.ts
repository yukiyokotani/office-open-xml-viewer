import type { CjkLang } from '@silurus/ooxml-core';
import type { Cell, RenderViewportOptions, Row, Styles, Worksheet } from '../../types.js';
import type { SheetAxis } from '../grid-axis-geometry.js';
import type { FrameAxis, PageLines, PageSelections, Rect, SheetFrame } from '../../render/sheet-frame.js';
import { resolveXf } from '../../render/cell-xf.js';
import { paintSheetFrame } from '../../renderer.js';
import { columnStyleIndex } from '../cell-style.js';
import { MAX_WORKSHEET_COL } from '../grid-geometry.js';
import type { DotAxis } from './dot-axis.js';
import { DOTS_PER_INCH } from './paper.js';
import type { Span } from './print-names.js';
import type { PrintPage, PrintPlan } from './print-plan.js';

const DOTS_PER_PX = DOTS_PER_INCH / 96;
/** A dot in CSS px, rounded up to a binary fraction. Paint adds and compares lengths:
 *  with this size each of them is exact, so cells that meet on paper meet in the
 *  numbers. Rounded down, a place would fall short of its dot, and lines that are put
 *  on whole dots (core `crispOffset`) would stand one dot off here and there. A page
 *  gets longer by less than one part in ten million. */
const DOT = Math.ceil(2 ** 26 / DOTS_PER_PX) / 2 ** 26;
const px = (dots: number): number => dots * DOT;

/** Lines reach beyond the edge of a cell by half the width of a thick or double
 *  border, 1.5 px, and by at most half a dot more for their place on whole dots. */
const LINE_REACH = 2;

type PaintOptions = Pick<RenderViewportOptions, 'loadedImages' | 'threeD' | 'regionMap' | 'chartEx' | 'regionalFormat'>;

/** Paint the cells and drawings of a page. Headings, which the plan leaves room for,
 *  and the page's headers and footers are not painted.
 *
 *  @param ctx measures CSS px from the corner of the paper. The caller has bound the
 *  fonts of the canvas (bindXlsxCanvasFonts).
 *  @param worksheet the sheet that `plan` divides, itself and not the viewer's copy of
 *  it, to which the sizes of drawings on the screen are bound
 *  @param printDigit see `PrintMetrics.printDigit` */
export function paintPrintPage(
  ctx: CanvasRenderingContext2D, worksheet: Worksheet, styles: Styles,
  plan: PrintPlan, page: PrintPage, printDigit: number, opts: PaintOptions = {}, cjkFallback?: CjkLang,
): void {
  ctx.save();
  ctx.translate(px(page.x), px(page.y));
  paintSheetFrame(ctx, worksheet, styles, pageFrame(plan, page, printDigit), opts, cjkFallback);
  ctx.restore();
}

/** The sizes of one page, for the renderer that also paints the screen. */
export function pageFrame(plan: PrintPlan, page: PrintPage, printDigit: number): SheetFrame {
  const cs = plan.scale / 100;
  const cols = frameAxis(plan.colAxis, page.cols, page.titleCols, page.range.headingWidth);
  const rows = frameAxis(plan.rowAxis, page.rows, page.titleRows, plan.headingHeight);
  const left = plan.rightToLeft ? 0 : cols.origin;
  return {
    cols, rows, cs,
    unzoomedRowAxis: { offsetOf: (index) => rows.axis.offsetOf(index) / cs },
    dpr: DOTS_PER_PX,
    mdw: printDigit / DOTS_PER_PX,
    pixel: 1 / DOTS_PER_PX,
    page: {
      gridLines: plan.gridLines,
      lines: outerLines({ x: left, y: rows.origin, w: cols.length - cols.origin, h: rows.length - rows.origin }),
      selections: (worksheet, styles) => (styles.cellXfs.some(({ alignH }) => alignH === 'centerContinuous')
        ? pageSelections(plan.colAxis, cols.axis, worksheet, styles) : undefined),
    },
  };
}

function frameAxis(dots: DotAxis, own: Span, titles: Span | undefined, heading: number): FrameAxis {
  const axis = pageAxis(dots);
  const bands = axis.bandsToCover(own.first, own.last);
  const lead = titles ? axis.bandsToCover(titles.first, titles.last) : [];
  const extent = (span: Span): number => axis.offsetOf(span.last + 1) - axis.offsetOf(span.first);
  const origin = px(heading);
  return {
    axis, bands, first: own.first, last: own.last, scrollOffset: 0, origin,
    lead: { first: lead[0]?.index ?? 1, bands: lead, last: lead.at(-1)?.index ?? 0 },
    length: origin + extent(own) + (titles ? extent(titles) : 0),
  };
}

function pageAxis(dots: DotAxis): SheetAxis {
  const offsetOf = (index: number): number => px(dots.offsetOf(index));
  const sizeOf = (index: number): number => offsetOf(index + 1) - offsetOf(index);
  return {
    offsetOf, sizeOf,
    bandsToCover(first, last) {
      const bands: { index: number; size: number }[] = [];
      // Steps over a run of hidden ones at once.
      const visibleFrom = (index: number): number => dots.lastEndingBy(dots.offsetOf(index)) + 1;
      for (let index = visibleFrom(first); index <= last; index = visibleFrom(index + 1)) {
        bands.push({ index, size: sizeOf(index) });
      }
      return bands;
    },
  };
}

/** Only on the edge of the block do lines go beyond the pane. The edge between titles
 *  and cells is one between two panes, as on the screen. A cell outside the pane, which
 *  is there for its text, has no lines: they would be cut in half. */
function outerLines(block: Rect): PageLines['lines'] {
  return (ctx, pane, cell, paint) => {
    if (cell.x + cell.w <= pane.x || cell.x >= pane.x + pane.w
      || cell.y + cell.h <= pane.y || cell.y >= pane.y + pane.h) return;
    const reach = (onEdge: boolean): number => (onEdge ? LINE_REACH : 0);
    const left = reach(cell.x === block.x && pane.x === block.x);
    const top = reach(cell.y === block.y && pane.y === block.y);
    const right = reach(cell.x + cell.w === block.x + block.w && pane.x + pane.w === block.x + block.w);
    const bottom = reach(cell.y + cell.h === block.y + block.h && pane.y + pane.h === block.y + block.h);
    if (!left && !top && !right && !bottom) return paint();
    const clip = (l: number, t: number, r: number, b: number): void => {
      ctx.restore();
      ctx.save();
      ctx.beginPath();
      ctx.rect(pane.x - l, pane.y - t, pane.w + l + r, pane.h + t + b);
      ctx.clip();
    };
    // A clip can only shrink, so the pane's own is taken off and put back.
    clip(left, top, right, bottom);
    paint();
    clip(0, 0, 0, 0);
  };
}

/** A selection may reach to the last column of the sheet, and in every row, if whole
 *  columns are styled: so no more is painted of it than the page needs, and its cells
 *  are found by number. */
function pageSelections(dots: DotAxis, axis: SheetAxis, worksheet: Worksheet, styles: Styles): PageSelections {
  const selects = (styleIndex: number): boolean => resolveXf(styles, styleIndex).xf.alignH === 'centerContinuous';
  const columns: boolean[] = [];
  let rows: Map<number, Row> | undefined;
  const cells = new Map<number, ReadonlyMap<number, Cell>>();
  const cellsOf = (row: number): ReadonlyMap<number, Cell> => {
    let own = cells.get(row);
    if (!own) {
      rows ??= new Map(worksheet.rows.map((each) => [each.index, each]));
      cells.set(row, own = new Map(rows.get(row)?.cells.map((cell) => [cell.col, cell])));
    }
    return own;
  };
  const selected = (row: number, col: number): boolean => {
    const cell = cellsOf(row).get(col);
    return cell?.styleIndex === undefined ? columns[col] ??= selects(columnStyleIndex(worksheet, col)) : selects(cell.styleIndex);
  };
  const valued = (row: number, col: number): boolean => (cellsOf(row).get(col)?.value.type ?? 'empty') !== 'empty';
  const merged = (row: number, col: number): boolean => (worksheet.mergeCells ?? []).some(({ top, left, bottom, right }) =>
    top <= row && row <= bottom && left <= col && col <= right);
  /** The first column from `col` on that is not hidden. */
  const visibleFrom = (col: number): number => dots.lastEndingBy(dots.offsetOf(col)) + 1;
  /** Whether a cell continues the selection to the left of it. */
  const continues = (row: number, col: number): boolean => selected(row, col) && !valued(row, col) && !merged(row, col);

  const width = (row: number, col: number): number => {
    const merge = (worksheet.mergeCells ?? []).reduce((first, { top, left, bottom }) =>
      (top <= row && row <= bottom && left > col && left < first && axis.sizeOf(left) > 0 ? left : first), MAX_WORKSHEET_COL + 1);
    let next = col + 1;
    for (; next < merge; next++) {
      if (selected(row, next) && !valued(row, next)) continue;
      const visible = visibleFrom(next);
      if (visible === next) break;
      next = visible - 1;
    }
    return axis.offsetOf(Math.min(next, merge)) - axis.offsetOf(col);
  };
  return {
    width,
    widen(overscan, rowIndices, firstCol, lastCol) {
      let { startCol, endCol } = overscan;
      const anchorKeys = new Set(overscan.anchorKeys);
      const after = visibleFrom(lastCol + 1);
      for (const row of rowIndices) {
        if (after <= MAX_WORKSHEET_COL && selected(row, lastCol) && !merged(row, lastCol) && continues(row, after)) {
          endCol = Math.max(endCol, after);
        }
        if (!continues(row, firstCol)) continue;
        for (let col = firstCol - 1; col >= 1; col--) {
          if (axis.sizeOf(col) === 0) continue;
          if (!selected(row, col) || merged(row, col)) break;
          // Without a value, too: no line stands between the two columns.
          startCol = Math.min(startCol, col);
          if (!valued(row, col)) continue;
          anchorKeys.add(`${row}:${col}`);
          break;
        }
      }
      return { startCol, endCol, anchorKeys };
    },
  };
}
