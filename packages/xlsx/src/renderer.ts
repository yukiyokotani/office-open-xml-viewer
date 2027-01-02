import { effectiveCellStyleIndex } from './internal/cell-style.js';
import type { CjkLang } from '@silurus/ooxml-core';
import type {
  Worksheet, Styles, CellFont, BorderEdge, CellXf, ViewportRange, RenderViewportOptions,
  XlsxLoadedFontSources,
} from './types.js';
import type {
  ChartThreeDRenderer, ChartRegionMapRenderer, ChartExRenderer,
} from '@silurus/ooxml-core';
import {
  resolveRegionalFormat, crispOffset, renderSparkline, hexToRgba,
} from '@silurus/ooxml-core';
import { shapePaintingFaces } from './shape-office-line.js';
import {
  formatCellValueWithColor, indexStyleNumFmts, type StyleNumFmtIndex,
} from './number-format.js';
import { beginCfPass, type CfResult, evaluateCf } from './conditional-format.js';
import { cellBaseRtl, resolveCellBidi } from './bidi-line.js';
import { formatA1 } from './a1.js';
import { setCoordinateIndexValue } from './renderer-coordinate-index.js';
import type { SheetAxis } from './internal/grid-axis-geometry.js';
import { drawingPanes, type DrawingPane } from './internal/drawing-panes.js';
import { drawingsInPaintOrder } from './internal/drawing-order.js';
import {
  colWidthToPx,
  pxToColWidth,
  rowHeightToPx,
  pxToRowHeight,
} from './internal/grid-metrics.js';
import type { RenderContext } from './render/context.js';
import {
  bindXlsxCanvasFonts, pinXlsxGridGeometry, getGridGeometryForWorksheet, buildFont, cellIndentPx,
  cellInsets,
} from './render/cell-fonts.js';
import {
  vMetricPx, cellSymbolPaint, symbolRichRuns, richRunSegments, paintedSlots, plainSlots,
  phoneticSlotMeasure, drawPhoneticBand, measureInFont, drawTextDecoLine, cellBreaksLines,
  unwrappedLineText, paintedCellRuns, type RichCellGeom, breaksAtLineFeedsOnly,
  singleLineVerticalAnchor, drawResolvedRichLine, fitNumberToCell, condenseToCell, numberPaintRoom,
  drawHashFill, drawNonWrapRichText, drawWrappedPlainText, drawWrappedRichText,
  cellHorizontalAlignment, shrinksToFit, shrinkToCell, scriptShiftPx,
} from './render/cell-text.js';
import {
  drawStackedText, stackedBreaks, stackedIndentPx, stackedSlots,
} from './render/stacked-text.js';
import {
  tableRunFontColor, styleFontColor, richRunsWithTableColor, layeredCellFont,
} from './render/table-style.js';
import { paintDataBar, cellIconPad, paintCellIcon } from './render/conditional-format-visuals.js';
import { drawCommentMarker } from './render/comment-marker.js';
import { rtlMirrorX } from './render/sheet-position.js';
import { resolveXf } from './render/cell-xf.js';
import { coordinateIndexIdentity, getSheetRenderCache } from './render/sheet-render-cache.js';
import { virtualizedTextOverflowOverscan } from './render/text-overflow.js';
import { paintCellPatternFill } from './render/cell-fill.js';
import {
  resolveMergeBorder, mergeBorders, renderBorder, pickStrongerEdge,
} from './render/cell-border.js';
import { renderHeaders } from './render/headers.js';
import type { SheetFrame } from './render/sheet-frame.js';
import { renderImages } from './render/picture.js';
import { setDrawingPassFaces } from './render/shape-text.js';
import { renderShape } from './render/shape.js';
import { renderCharts } from './render/chart.js';
import { renderSlicers } from './render/slicer.js';

export {
  bindXlsxCanvasFonts, bindXlsxWorksheetFonts, pinXlsxGridGeometry, type XlsxFontData,
  XlsxTextCoverage, cssTailFor, fontStackFor, computeMdw, getMdwForWorksheet,
  getGridGeometryForWorksheet, resolvedThemeCellFont,
} from './render/cell-fonts.js';
export {
  drawPhoneticBand, wrapParagraphLines, layoutRichTextLines, generalHorizontalAlignment,
  type RichCellGeom, drawResolvedRichLine, drawNonWrapRichText, drawWrappedPlainText,
  drawWrappedRichText,
} from './render/cell-text.js';
export { inheritSheetRenderCache } from './render/sheet-render-cache.js';
export { markAutoRowHeightsPrepared } from './render/auto-row-height.js';

export { colWidthToPx, pxToColWidth, rowHeightToPx, pxToRowHeight };
export type { XlsxLoadedFontSources };
// Fallback Max Digit Width when the workbook's default font isn't known.
// Calibri 11 pt at 96 DPI ≈ 8 px (Canvas2D measurement), matching the EMU
// offsets Excel 365 writes into <xdr:twoCellAnchor>. ECMA-376 §18.3.1.13
// defines MDW as the maximum rendered width among the digits 0-9 of the
// workbook's default font; measured in Excel, that is `<fonts>[0]`, not the
// Normal cell style's font (which only sets the automatic row-height
// baseline). The value depends on that font and size (e.g. Meiryo UI 10 pt
// yields MDW ≈ 6 px).
export const HEADER_W = 50;
export const HEADER_H = 22;

// Thin line drawn between frozen and scrollable areas
const FREEZE_LINE_COLOR = '#7a7a7a';

function drawAutoFilterArrow(ctx: CanvasRenderingContext2D, cx: number, cy: number, cw: number, ch: number): void {
  const sz = Math.max(6, Math.round(Math.min(cw, ch) * 0.45));
  const x = cx + cw - sz - 1;
  const y = cy + ch - sz - 1;
  ctx.save();
  ctx.fillStyle = '#D0D0D0';
  ctx.fillRect(x, y, sz, sz);
  ctx.fillStyle = '#444444';
  const tri = sz * 0.55;
  const tx = x + (sz - tri) / 2;
  const ty = y + (sz - tri * 0.5) / 2;
  ctx.beginPath();
  ctx.moveTo(tx, ty);
  ctx.lineTo(tx + tri, ty);
  ctx.lineTo(tx + tri / 2, ty + tri * 0.5);
  ctx.closePath();
  ctx.fill();
  ctx.restore();
}

/** The grid lines of a cell: its bottom edge, and the others as asked. */
function strokeGridLines(
  ctx: CanvasRenderingContext2D, x: number, y: number, w: number, h: number, dpr: number,
  right: boolean, top: boolean, left: boolean,
): void {
  ctx.strokeStyle = '#d0d0d0';
  ctx.lineWidth = 0.5;
  ctx.beginPath();
  if (right) {
    const rx = x + w + crispOffset(x + w, 0.5, dpr);
    ctx.moveTo(rx, y);
    ctx.lineTo(rx, y + h);
  }
  const by = y + h + crispOffset(y + h, 0.5, dpr);
  ctx.moveTo(x, by);
  ctx.lineTo(x + w, by);
  if (top) {
    const ty = y + crispOffset(y, 0.5, dpr);
    ctx.moveTo(x, ty);
    ctx.lineTo(x + w, ty);
  }
  if (left) {
    const lx = x + crispOffset(x, 0.5, dpr);
    ctx.moveTo(lx, y);
    ctx.lineTo(lx, y + h);
  }
  ctx.stroke();
}

/** The rows and columns outside a pane in which merges begin that reach into it. */
function anchorsOutside(
  worksheet: Worksheet, rowIndices: readonly number[], colIndices: readonly number[],
): { rows: number[]; cols: number[] } {
  const own = { rows: new Set(rowIndices), cols: new Set(colIndices) };
  const rows = new Set<number>(), cols = new Set<number>();
  const meets = (indices: readonly number[], first: number, last: number): boolean =>
    indices.length > 0 && first <= indices[indices.length - 1] && last >= indices[0];
  for (const { top, left, bottom, right } of worksheet.mergeCells ?? []) {
    if (!meets(rowIndices, top, bottom) || !meets(colIndices, left, right)) continue;
    if (!own.rows.has(top)) rows.add(top);
    if (!own.cols.has(left)) cols.add(left);
  }
  return { rows: [...rows], cols: [...cols] };
}

// ────────────────────────────────────────────────────────────────
// Render one rectangular region of cells
// ────────────────────────────────────────────────────────────────
function renderQuadrant(
  ctx: CanvasRenderingContext2D,
  rc: RenderContext,
  startRow: number, startCol: number,
  colWidths: number[], rowHeights: number[],
  colIndices: readonly number[], rowIndices: readonly number[],
  pixOffsetX: number, pixOffsetY: number,
  originX: number, originY: number,
  clipX: number, clipY: number, clipW: number, clipH: number,
  cjkFallback?: CjkLang,
): void {
  if (clipW <= 0 || clipH <= 0) return;

  const { styles, cellMap, mergeAnchorMap, mergeSkipSet, cfOf, cs, dpr } = rc;
  // One numFmt index, built at the first formatted cell, for the rest of
  // this pass (`styles` is library-owned parsed data; see indexStyleNumFmts).
  let numFmtIndex: StyleNumFmtIndex | undefined;
  const page = rc.pageLines;
  // The row and the column of a merge that began outside the page are painted too, so
  // that its anchor is an ordinary one. They stand before the others in the lists and
  // need not be next to them.
  let ownRow = 0, ownCol = 0;
  if (page) {
    const anchors = anchorsOutside(rc.worksheet, rowIndices, colIndices);
    [ownRow, ownCol] = [anchors.rows.length, anchors.cols.length];
    colWidths = [...anchors.cols.map((col) => rc.colAxis.sizeOf(col)), ...colWidths];
    rowHeights = [...anchors.rows.map((row) => rc.rowAxis.sizeOf(row)), ...rowHeights];
    colIndices = [...anchors.cols, ...colIndices];
    rowIndices = [...anchors.rows, ...rowIndices];
  }
  const numCols = colWidths.length;
  const numRows = rowHeights.length;
  const visibleRows = new Set(rowIndices);
  const visibleCols = new Set(colIndices);

  // RTL grid mirror (ECMA-376 §18.3.1.87). Maps a left-anchored cell rect
  // [x, x+w] to its mirror [canvasW - x - w, canvasW - x] within the
  // cell-area band. Because the LTR cell area is [hw, canvasW] and the RTL
  // cell area is [0, canvasW - hw] (header strip moves to the right), the
  // transform for any cell/quadrant collapses to `canvasW - x - w`. Applied
  // to every column x (so fills, borders, gridlines, text positions, merge
  // spans and the clip rect all mirror) while leaving glyphs un-flipped and
  // cell-level left/right alignment physical.
  const mirrorX = (x: number, w: number): number => rc.rtl ? rtlMirrorX(x, w, rc.canvasW) : x;

  const pane = { x: mirrorX(clipX, clipW), y: clipY, w: clipW, h: clipH };
  // In a right-to-left sheet the column before lies across the right edge of a cell.
  // The screen does not regard that yet.
  const beforeIsRight = page !== undefined && rc.rtl;
  const gridLines = page ? page.gridLines : rc.worksheet.isChartSheet !== true && rc.worksheet.showGridlines !== false;
  const strokeGrid: typeof strokeGridLines = page
    ? (...args) => page.lines(ctx, pane, { x: args[1], y: args[2], w: args[3], h: args[4] }, () => strokeGridLines(...args))
    : strokeGridLines;
  const strokeBorder: typeof renderBorder = page
    ? (...args) => page.lines(ctx, pane, { x: args[2], y: args[3], w: args[4], h: args[5] }, () => renderBorder(...args))
    : renderBorder;

  // Canvas x for each column
  const colXs: number[] = [];
  let x = -pixOffsetX;
  for (let ci = 0; ci < ownCol; ci++) colXs.push(x + rc.colAxis.offsetOf(colIndices[ci]) - rc.colAxis.offsetOf(startCol));
  for (let ci = ownCol; ci < numCols; ci++) {
    colXs.push(x);
    x += colWidths[ci];
  }

  // Canvas y for each row
  const rowYs: number[] = [];
  let y = -pixOffsetY;
  for (let ri = 0; ri < ownRow; ri++) rowYs.push(y + rc.rowAxis.offsetOf(rowIndices[ri]) - rc.rowAxis.offsetOf(startRow));
  for (let ri = ownRow; ri < numRows; ri++) {
    rowYs.push(y);
    y += rowHeights[ri];
  }

  ctx.save();
  ctx.beginPath();
  ctx.rect(pane.x, pane.y, pane.w, pane.h);
  ctx.clip();

  // Deferred text drawing. Excel renders cell text on top of *all* cell
  // backgrounds, so a left-aligned overflow into an adjacent empty cell with
  // a white fill stays visible. If we drew fill+text per cell in one pass,
  // the next cell's fill would overpaint the previous cell's overflow.
  const textTasks: Array<() => void> = [];

  // Deferred merged-cell border drawing. Cell gridlines (#d0d0d0) are stroked
  // interleaved with cell borders inside the grid loop, at each cell's right +
  // bottom edge. For a 1×1 cell that ordering is harmless (within a row the
  // left neighbour is visited — and draws its right gridline — before the cell
  // strokes its own left border over it). A merged anchor, however, draws its
  // border ONCE at full span height/width during the anchor's row, while the
  // cells in the column to the left of the covered rows are visited in LATER
  // rows and stroke their right gridline over the merge's already-drawn left
  // border — shaving a device column off it (sample-30 B14:B23 left edge read
  // thinner/greyer below the anchor). Excel treats an explicit cell border as
  // replacing the gridline on that edge, so the merge perimeter must sit above
  // every gridline. Defer it to a pass flushed after the whole grid loop (but
  // before text, which stays on top — same z-order as the per-cell path).
  const mergeBorderTasks: Array<() => void> = [];

  // Deferred NON-merged cell borders + table-style overlays. Two-pass painting:
  // every cell fill (and the gray sheet gridlines) is laid down in the main
  // loop (pass 1); all styled cell borders run here (pass 2), AFTER every fill.
  // This removes the latent "a neighbour's fill over-paints a shared border"
  // bug structurally — once borders are deferred past all fills, no fill can
  // erase them — so the old `invertedTop`/`invertedLeft` inherit-and-repair
  // mechanism is gone (only genuine conflict resolution via `pickStrongerEdge`
  // remains). Mirrors docx PR #545 and the pptx renderer's two-pass order.
  const borderTasks: Array<() => void> = [];

  // Conditional formats that give or clear an edge; the dxfs are asked first,
  // as few have a border at all.
  const formatsEdges = (styles.dxfs ?? []).some(({ border: b }) =>
    b && (b.left?.style || b.right?.style || b.top?.style || b.bottom?.style));

  const weighsFormats = formatsEdges && (rc.worksheet.conditionalFormats ?? []).some(cf => cf.firstMatch);
  const ownEdge = (row: number, col: number, side: 'left' | 'right' | 'top' | 'bottom'): BorderEdge | null => {
    const cell = cellMap.get(`${row}:${col}`);
    return cell ? resolveXf(styles, effectiveCellStyleIndex(rc.worksheet, cell, col)).border[side] ?? null : null;
  };

  /** A cell's edge as the neighbour across it leaves it. A conditional format
   *  that gives or clears the edge of either cell stands above the own edges of
   *  both, whatever their weight, and one that gives it above one that clears
   *  it (Windows Excel PDFs of 22 cases on all four sides). Two given edges,
   *  and two own ones where the neighbour would not draw its own (`adopts`),
   *  leave the stronger. A hidden neighbour takes no part.
   *
   *  Where only the first matching format of a block applies (`firstMatch`),
   *  an edge that a format gives is weighed like an own one. */
  const sharedEdge = (
    own: BorderEdge | null | undefined, format: BorderEdge | null | undefined,
    row: number, col: number, facingSide: 'left' | 'right' | 'top' | 'bottom', adopts: boolean,
  ): BorderEdge | null => {
    const edge = own ?? null;
    if (!(facingSide === 'top' || facingSide === 'bottom' ? rc.rowAxis.sizeOf(row) : rc.colAxis.sizeOf(col))) {
      return edge;
    }
    const over = formatsEdges ? cfOf(row, col).border?.[facingSide] : undefined;
    if (weighsFormats) {
      if (!adopts) return edge;
      const facing = over?.style ? over : ownEdge(row, col, facingSide);
      return facing?.style ? pickStrongerEdge(edge, facing) : edge;
    }
    const given = over?.style && over.style !== 'none' ? over : null;
    const givenHere = format?.style && format.style !== 'none';
    // The neighbour draws the edge it is given; here it only hides this one.
    if (given && !givenHere) return adopts ? given : null;
    if (over?.style && !given && !givenHere) return null;
    if (given) return pickStrongerEdge(edge, given);
    if (format?.style || !adopts) return edge;
    const facing = ownEdge(row, col, facingSide);
    return facing?.style ? pickStrongerEdge(own, facing) : edge;
  };

  // Pre-pass: merge cells whose anchor lies outside this viewport quadrant but whose
  // span overlaps it (e.g. scrolled past the anchor row/col, or the anchor is in a
  // frozen quadrant while we are rendering the scrollable quadrant).
  for (const mc of page ? [] : rc.worksheet.mergeCells ?? []) {
    const aRow = mc.top, aCol = mc.left;
    // If anchor is within the main loop range, skip — handled normally below.
    if (visibleRows.has(aRow) && visibleCols.has(aCol)) continue;
    // Skip if merge span has no overlap with this viewport.
    if (!rowIndices.some((row) => row >= mc.top && row <= mc.bottom)) continue;
    if (!colIndices.some((col) => col >= mc.left && col <= mc.right)) continue;

    const info = rc.mergeAnchorMap.get(`${aRow}:${aCol}`);
    if (!info) continue;

    // Sparse cumulative axes keep far off-screen anchors O(log custom bands)
    // instead of walking every intervening row/column.
    let aCx = originX - pixOffsetX
      + rc.colAxis.offsetOf(aCol) - rc.colAxis.offsetOf(startCol);
    let aCy = originY - pixOffsetY
      + rc.rowAxis.offsetOf(aRow) - rc.rowAxis.offsetOf(startRow);

    const cW = info.totalW, cH = info.totalH;
    // Cull by the full merge rectangle, as the main loop culls merge anchors.
    // A merge wholly outside the clip contributes nothing visible; its shared
    // edge is left to the first-column edge handling of the visible cell.
    if (aCx + cW <= clipX || aCx >= clipX + clipW || aCy + cH <= clipY || aCy >= clipY + clipH) {
      continue;
    }
    aCx = mirrorX(aCx, cW);
    const key = `${aRow}:${aCol}`;
    const cell = rc.cellMap.get(key);
    const { font, fill, border, xf } = resolveXf(
      styles, effectiveCellStyleIndex(rc.worksheet, cell, aCol),
    );
    const cf = cfOf(aRow, aCol);
    const effectiveFill = cf.fill ?? fill;
    // Same layers as the main path's merged anchor: the Table / PivotTable
    // style fill under the cell's own fill, and its font beneath CF.
    const styleFormat = rc.structuredStyleMap.get(key);

    if (!paintCellPatternFill(ctx, effectiveFill, aCx, aCy, cW, cH) && styleFormat?.fill) {
      paintCellPatternFill(ctx, styleFormat.fill, aCx, aCy, cW, cH);
    }
    paintDataBar(ctx, cf.dataBar, aCx, aCy, cW, cH);
    // Defer this off-screen-anchored merge's border too: its in-viewport span
    // is exposed to the same gridline overpaint (left-column cells in the
    // covered rows stroke their right gridline over it in the main loop). Note
    // this pre-pass draws its own text *inline* below (the main loop defers
    // text via `textTasks`), so the deferred border ends up above this cell's
    // text rather than below it — visible only if a *thick* border grazed the
    // padding-inset, clipped text of an off-screen-anchored merge. Routing this
    // pre-pass text through `textTasks` for full gridline<border<text parity is
    // a follow-up; the current order is visually inert.
    const mergedBorder = resolveMergeBorder(border, aRow, aCol, info.right, info.bottom, rc.cellMap, styles);
    const preBorder = mergeBorders(mergedBorder, cf.border);
    mergeBorderTasks.push(() => renderBorder(ctx, preBorder, aCx, aCy, cW, cH, dpr));

    if (!cell) continue;
    const unfitted = formatCellValueWithColor(cell, styles, cf.numFmt, rc.worksheet.date1904, numFmtIndex ??= indexStyleNumFmts(styles.numFmts), rc.regionalFormat);
    if (!unfitted.text || (unfitted.text === '0' && rc.worksheet.showZeros === false)) continue;
    if (cf.hideValue) {
      paintCellIcon(ctx, cf.iconSet, aCx, aCy, cW, cH, cellIconPad(cf.iconSet, font.size, cs), xf, true);
      continue;
    }

    const fontForDraw = layeredCellFont(font, cf, styleFormat);
    const fontCss = ctx.font = buildFont(ctx, fontForDraw, cs, cjkFallback, unfitted.text);
    const hyperlinkUrl = rc.hyperlinkMap.get(key);
    // Colour precedence (as the main path): hyperlink theme colour >
    // conditional-formatting font colour > number-format section colour
    // ([Red] etc., §18.8.30) > Table / PivotTable style colour > the cell's
    // own font colour (a cell's own colour beats the style's; see
    // styleFontColor).
    const tableFontColor = styleFontColor(styleFormat, xf);
    const textColor = hyperlinkUrl
      ? '#0563C1'
      : (cf.fontColor ?? unfitted.color ?? tableFontColor ?? font.color);
    ctx.fillStyle = textColor ? hexToRgba(textColor) : '#000000';

    const paddingX = 3, paddingY = 2;
    const alignH = cellHorizontalAlignment(cell, xf, unfitted);
    const alignV = xf.alignV ?? 'bottom';
    const indent = cellInsets(ctx, xf, alignH, cellIndentPx(ctx, rc.worksheet, xf, cs), unfitted);
    // The icon of an icon set is painted and its width reserved as in the
    // main loop, so neither the icon nor the text changes when the anchor
    // scrolls out of view.
    const iconW = cellIconPad(cf.iconSet, font.size, cs);
    paintCellIcon(ctx, cf.iconSet, aCx, aCy, cW, cH, iconW, xf);
    const leftPad = paddingX + indent.left + iconW;
    // The cell less the indent of a right-aligned value: what its text is
    // placed in.
    const textCellW = cW - indent.right;
    // A General number shortens to the merged width (issue #2179) exactly as
    // in the main loop.
    const fit = fitNumberToCell(ctx, rc, cell, unfitted, xf, fontForDraw, fontCss, alignH, cW, iconW, indent.authored, cjkFallback);
    const formatted = fit.formatted;
    // The value as it paints: one line unless it breaks lines, in its painted
    // form (symbol-encoded faces, symbol-paint.ts).
    const breaksLines = cellBreaksLines(cell, xf);
    const isStacked = xf.textRotation === 255;
    const keepsLineFeeds = breaksLines || isStacked;
    const text = keepsLineFeeds ? formatted.text : unwrappedLineText(formatted.text);
    const painted = cellSymbolPaint(ctx, fontForDraw, text, cs, cjkFallback);
    if (painted.font !== fontForDraw) ctx.font = buildFont(ctx, painted.font, cs, cjkFallback, painted.text);

    ctx.save();
    ctx.beginPath();
    ctx.rect(aCx, aCy, cW, cH);
    ctx.clip();

    if (formatted.fill) {
      drawHashFill(ctx, aCx, aCy, cW, cH, alignV, fontForDraw, cs, rc.canvasW, cjkFallback, fit.hashCount === undefined
        ? undefined : { count: fit.hashCount, x: aCx, width: cW, iconW });
      ctx.restore();
      continue;
    }

    let textX: number;
    if (alignH === 'right') { textX = aCx + textCellW - paddingX; ctx.textAlign = 'right'; }
    else if (alignH === 'center') { textX = aCx + cW / 2; ctx.textAlign = 'center'; }
    else { textX = aCx + leftPad; ctx.textAlign = 'left'; }
    if (!isStacked && !text.includes('\n')) {
      condenseToCell(ctx, fit.shownAdvance, numberPaintRoom(alignH, textCellW, leftPad - paddingX, paddingX), textX);
    }

    // Text layout mirrors the main loop's merged-anchor path (see the
    // `breaksLines` branches below): such cells split into lines via
    // wrapTextLines / layoutRichTextLines and flow vertically per alignV.
    // Using the same code keeps the off-screen-anchor pre-pass and the
    // in-viewport-anchor path identical, so a merged cell renders the same
    // text whether or not its top-left anchor cell is scrolled out of view.
    // Rich runs take the table style's font color by the measured run rule
    // (richRunsWithTableColor); runs without <rPr> through the base font.
    const tableRunColor = tableRunFontColor(styleFormat, xf);
    const rawRuns = paintedCellRuns(cell, keepsLineFeeds);
    const richBaseFont = tableRunColor != null ? { ...fontForDraw, color: tableRunColor } : fontForDraw;
    const colouredRuns = rawRuns && richRunsWithTableColor(rawRuns, tableRunColor);
    // A plain value in two faces paints as runs (symbolRichRuns), as in the
    // main loop.
    const symbolRuns = symbolRichRuns(ctx, colouredRuns, richBaseFont, cs, cjkFallback, painted);
    const runBase = symbolRuns && !colouredRuns?.length
      ? { ...fontForDraw, color: textColor, underline: fontForDraw.underline || !!hyperlinkUrl } : richBaseFont;
    const runs = symbolRuns ?? colouredRuns;
    const hasRichText = runs && runs.length > 0;

    if (isStacked) {
      drawStackedText(
        ctx, stackedSlots(ctx, hasRichText ? paintedSlots(runs, runBase) : plainSlots(text, painted, textColor)),
        stackedBreaks(cell, xf),
        { x: aCx, y: aCy, width: cW, height: cH, alignH: xf.alignH ?? 'general', alignV,
          leftPad: paddingX + iconW, paddingX, paddingY,
          ...stackedRoom(ctx, rc, xf, cs, aRow, mc.bottom) },
        cs, hasRichText ? cf.fontColor : undefined, cjkFallback,
      );
      ctx.restore();
      continue;
    }

    const geom: RichCellGeom = {
      alignH, alignV, cx: aCx, cy: aCy, cellW: textCellW, cellH: cH, leftPad, paddingX, paddingY,
      lineFeedsOnly: breaksAtLineFeedsOnly(cell, xf),
    };
    if (shrinksToFit(cell, xf)) {
      const width = symbolRuns
        ? richRunSegments(ctx, symbolRuns, runBase, cs, cjkFallback).reduce((sum, seg) => sum + seg.width, 0)
        : ctx.measureText(painted.text).width;
      ctx.font = buildFont(ctx, painted.font, cs, cjkFallback, painted.text);
      shrinkToCell(ctx, width, textCellW - leftPad - paddingX, textX, geom);
    }
    if (breaksLines && hasRichText) {
      // Same helper as the in-viewport wrap path so an off-screen-anchored merge
      // renders identical wrapped rich text — per-run fonts, super/subscript,
      // underline/strike, and bidi (previously this pre-pass drew only plain
      // per-segment fonts).
      drawWrappedRichText(
        ctx, runs, runBase,
        geom,
        cs, dpr, { fontColor: cf.fontColor, readingOrder: xf.readingOrder }, cjkFallback
      );
    } else if (breaksLines) {
      drawWrappedPlainText(
        ctx,
        painted.text,
        textX,
        painted.font,
        geom,
        cs,
      );
    } else if (hasRichText) {
      // Non-wrap rich text — same helper as the in-viewport path so an
      // off-screen-anchored merge renders identical per-run text on one line
      // instead of joined base-font text.
      drawNonWrapRichText(
        ctx, runs, runBase,
        geom,
        cs, dpr, { fontColor: cf.fontColor, readingOrder: xf.readingOrder }, cjkFallback
      );
    } else {
      const { baseline, textY } = singleLineVerticalAnchor(geom);
      ctx.textBaseline = baseline;
      ctx.fillText(painted.text, textX, textY);
    }
    ctx.restore();
  }

  for (let ri = 0; ri < numRows; ri++) {
    const rowIndex = rowIndices[ri];
    const cy = originY + rowYs[ri];
    const ch = rowHeights[ri];
    const rowOutsideClip = cy + ch <= clipY || cy >= clipY + clipH;
    if (rowOutsideClip) {
      // A merge anchor can remain in the materialized row-band list after its
      // own row rectangle has scrolled behind the header. Keep that row alive
      // when the full merged height still intersects the pane; the per-cell
      // cull below performs the corresponding exact rectangle check.
      const mergedRowIntersects = colIndices.some((colIndex) => {
        const merge = mergeAnchorMap.get(`${rowIndex}:${colIndex}`);
        return merge != null && cy + merge.totalH > clipY && cy < clipY + clipH;
      });
      if (!mergedRowIntersects) continue;
    }

    // Pre-compute centerContinuous ranges in this row. ECMA-376 §18.18.40:
    // a contiguous run of cells whose alignment is `centerContinuous` is
    // treated as a single visual span — Excel hides the default gridlines
    // *and* the explicit cell borders inside the run, so the run reads as
    // one merged-looking span with only the outer perimeter visible.
    //
    // A run is bounded by either (a) a non-centerContinuous cell, or
    // (b) another centerContinuous cell that itself carries a value —
    // the spec says spanned cells reference the same style id while only
    // the anchor holds the displayed value. Two anchors in a row therefore
    // mean two adjacent runs, with the border between them visible.
    const suppressRightGridCol = new Set<number>();
    const suppressLeftGridCol = new Set<number>();
    const [towardsNext, towardsBefore] = beforeIsRight
      ? [suppressLeftGridCol, suppressRightGridCol] : [suppressRightGridCol, suppressLeftGridCol];
    let runStart = -1;
    const closeRun = (endExclusive: number) => {
      if (runStart >= 0 && endExclusive - runStart >= 2) {
        for (let k = runStart; k < endExclusive - 1; k++) towardsNext.add(k);
        for (let k = runStart + 1; k < endExclusive; k++) towardsBefore.add(k);
      }
      runStart = -1;
    };
    for (let ci = ownCol; ci <= numCols; ci++) {
      let isCC = false;
      let hasValue = false;
      if (ci < numCols && colIndices[ci] <= rc.selectionLastCol) {
        const ckey = `${rowIndex}:${colIndices[ci]}`;
        if (!mergeSkipSet.has(ckey) && !mergeAnchorMap.has(ckey)) {
          const c = cellMap.get(ckey);
          const cXf = resolveXf(
            styles, effectiveCellStyleIndex(rc.worksheet, c, colIndices[ci]),
          ).xf;
          isCC = cXf.alignH === 'centerContinuous';
          hasValue = !!(c && c.value && c.value.type !== 'empty');
        }
      }
      if (!isCC) {
        closeRun(ci);
      } else if (hasValue && runStart >= 0 && ci > runStart) {
        // New anchor: close previous run [runStart, ci) and start a fresh one.
        closeRun(ci);
        runStart = ci;
      } else if (runStart < 0) {
        runStart = ci;
      }
    }

    // Measured overflow overscan can prepend columns before the pane's first
    // viewport column (off-screen anchors, or frozen-column anchors drawn in
    // the scrollable pane). That first column keeps its first-column edge
    // handling unless the prepended column beside it is painted, in which
    // case that cell strokes the shared edge itself.
    let leftNeighbourCulled = true;
    for (let ci = 0; ci < numCols; ci++) {
      const colIndex = colIndices[ci];
      const ltrCx = originX + colXs[ci];
      const cw = colWidths[ci];
      const leftCulled = colIndex === rc.firstViewportCol && leftNeighbourCulled;
      // Cull against the (un-mirrored) clip band — visibility is preserved
      // by the mirror, so the LTR test is correct for both directions.
      const key = `${rowIndex}:${colIndex}`;
      // Of a row or column that is here for a merge only the anchors are painted, and
      // of these not the ones that are hidden as a whole. It may be a hidden one.
      if (ci < ownCol || ri < ownRow) {
        const merge = mergeAnchorMap.get(key);
        if (!merge || merge.totalW === 0 || merge.totalH === 0) continue;
      }
      if (mergeSkipSet.has(key)) {
        // A covered cell is painted (by its anchor or the pre-pass) only
        // where its own band reaches the clip.
        leftNeighbourCulled = ltrCx + cw <= clipX || ltrCx >= clipX + clipW;
        continue;
      }

      // Use the authored merge rectangle for virtualization. A merge anchor's
      // own row/column band may remain materialized while that single band is
      // already fully clipped; Excel keeps painting the anchor until the full
      // merged range has left the pane.
      const mergeInfo = mergeAnchorMap.get(key);
      const cellW = mergeInfo ? mergeInfo.totalW : cw;
      const cellH = mergeInfo ? mergeInfo.totalH : ch;
      const horizontallyOutside = ltrCx + cellW <= clipX || ltrCx >= clipX + clipW;
      const verticallyOutside = cy + cellH <= clipY || cy >= clipY + clipH;
      if (
        verticallyOutside ||
        (horizontallyOutside && !rc.overflowTextAnchors.has(key))
      ) {
        leftNeighbourCulled = true;
        continue;
      }
      // On a page a cell outside gives only its text, and no line.
      leftNeighbourCulled = page !== undefined && (horizontallyOutside || ci < ownCol);
      // Mirror the cell's canvas x for RTL. Uses the *full* drawn width
      // (merge span included) so the rect lands at the correct mirror band.
      const cx = mirrorX(ltrCx, cellW);

      const cell = cellMap.get(key);
      const styleIndex = effectiveCellStyleIndex(rc.worksheet, cell, colIndex);
      const { font, fill, border, xf } = resolveXf(styles, styleIndex);
      const cf = cfOf(rowIndex, colIndex);
      const effectiveFill = cf.fill ?? fill;
      // Background fill (base or CF override). ECMA-376 §18.8.22 ST_PatternType.
      // - solid/gray*: blend fgColor with bgColor at the pattern's fg coverage.
      // - directional hatches (dark/light Horizontal/Vertical/Down/Up/Grid/
      //   Trellis): render via a small repeating tile using createPattern so
      //   the hatch actually shows, rather than approximating as a blend.
      let hasCellBackground = paintCellPatternFill(ctx, effectiveFill, cx, cy, cellW, cellH);
      // Table / PivotTable style fill (§18.8.41) under the cell's own fill.
      const styleFormat = rc.structuredStyleMap.get(key);
      if (!hasCellBackground && styleFormat?.fill) {
        hasCellBackground = paintCellPatternFill(ctx, styleFormat.fill, cx, cy, cellW, cellH);
      }

      // Comment indicator triangle — drawn above fill but below borders so
      // borders still read cleanly around the cell edge.
      if (rc.commentCells.has(key)) {
        drawCommentMarker(ctx, cx, cy, cellW, cellH);
      }

      paintDataBar(ctx, cf.dataBar, cx, cy, cellW, cellH);

      // Sparkline (Office 2010 x14:sparklineGroup). Drawn after the cell
      // background but before borders / text so borders frame the sparkline
      // and any cell text overlays it (matches Excel's z-order, and lets
      // a label like "Trend" share the same cell as the sparkline).
      const sparkModel = rc.sparklineMap.get(key);
      if (sparkModel) {
        renderSparkline(ctx, { x: cx, y: cy, w: cellW, h: cellH }, sparkModel);
      }

      // Grid lines – draw only right + bottom edges once per cell (avoids double-drawing at
      // shared cell boundaries). crispOffset snaps each line onto the device
      // pixel grid so we get a crisp 1-device-pixel result at any dpr (a fixed
      // 0.5/dpr offset blurs at even device widths, e.g. dpr=3).
      // Skipped when the sheet has `<sheetView showGridLines="0">` (View →
      // Gridlines unchecked; ECMA-376 §18.3.1.83).
      if (gridLines && !hasCellBackground) {
        strokeGrid(ctx, cx, cy, cellW, cellH, dpr, !suppressRightGridCol.has(ci), ri === ownRow,
          page ? cx === pane.x && !suppressLeftGridCol.has(ci) : leftCulled);
      }

      // Cell borders (base + any CF borders overlaid via per-edge merge).
      // For merged anchors, combine the anchor's border with the right/bottom
      // edges from the constituent cells on those edges (ECMA-376 §18.3.1.55).
      const baseBorder = mergeInfo
        ? resolveMergeBorder(border, rowIndex, colIndex, mergeInfo.right, mergeInfo.bottom, cellMap, styles)
        : border;
      let mergedBorder = mergeBorders(baseBorder, cf.border);
      // Table / PivotTable style edges (§18.8.41) fill the edges the cell
      // leaves unset.
      if (styleFormat) {
        mergedBorder = {
          ...mergedBorder,
          top: mergedBorder.top?.style ? mergedBorder.top : (styleFormat.top ?? mergedBorder.top),
          bottom: mergedBorder.bottom?.style ? mergedBorder.bottom : (styleFormat.bottom ?? mergedBorder.bottom),
          left: mergedBorder.left?.style ? mergedBorder.left : (styleFormat.left ?? mergedBorder.left),
          right: mergedBorder.right?.style ? mergedBorder.right : (styleFormat.right ?? mergedBorder.right),
        };
      }
      // An edge that a conditional format clears (`none`) has now hidden the
      // cell's and the table style's edge; from here on it is simply absent.
      if (cf.border) {
        const drawn = (edge: BorderEdge | null | undefined) => (edge?.style === 'none' ? null : edge ?? null);
        mergedBorder = {
          ...mergedBorder,
          left: drawn(mergedBorder.left), right: drawn(mergedBorder.right),
          top: drawn(mergedBorder.top), bottom: drawn(mergedBorder.bottom),
        };
      }
      // centerContinuous: hide internal vertical borders so the run reads as
      // one visual span (matches Excel — see precompute block above).
      if (suppressRightGridCol.has(ci) || suppressLeftGridCol.has(ci)) {
        mergedBorder = {
          ...mergedBorder,
          left: suppressLeftGridCol.has(ci) ? null : mergedBorder.left,
          right: suppressRightGridCol.has(ci) ? null : mergedBorder.right,
        };
      }
      // Shared-edge conflict resolution (ECMA-376 §18.18.3). Two adjacent cells
      // share the boundary along their common row / column edge. In the two-pass
      // order each cell's border closure runs after every fill, so the upper
      // cell's `bottom` (and the left cell's `right`) is never erased — it is
      // always drawn by that neighbour. So for an INTERIOR cell we only touch our
      // own top / left when *we* also define an edge there that conflicts, and
      // render the stronger of the two. Adopting a neighbour's edge we don't
      // define would double-stroke it (two strokes compounding to an over-dark
      // rule — sample-27) or paint a spurious line over a fill-less cell
      // (sample-6). This replaces the old fill-repair (`paintedFill` gate +
      // `invertedTop` / `invertedLeft`), which is gone.
      //
      // EXCEPTION — the quadrant's first rendered row/column (`ri === 0` /
      // `leftCulled`):
      // the upper / left neighbour lies OUTSIDE this quadrant (the viewport has
      // no top/left overscan — viewer.ts walks forward from startRow/startCol
      // with a +2 buffer only at the bottom/right), so when scrolled it is never
      // iterated and never strokes its own facing edge. There we adopt the
      // neighbour's edge even when our own side is unset, so a boundary authored
      // only as the neighbour's bottom/right still shows at the viewport edge.
      if (ri === ownRow || mergedBorder.top?.style) {
        mergedBorder = {
          ...mergedBorder, top: sharedEdge(mergedBorder.top, cf.border?.top, rowIndex - 1, colIndex, 'bottom', true),
        };
      }
      // Skip when the left edge was deliberately suppressed for a
      // centerContinuous run (ECMA-376 §18.18.40) — otherwise the
      // neighbour's xf.right re-introduces the internal vertical we just hid.
      if (beforeIsRight && leftCulled && !suppressRightGridCol.has(ci)) {
        mergedBorder = {
          ...mergedBorder, right: sharedEdge(mergedBorder.right, cf.border?.right, rowIndex, colIndex - 1, 'left', true),
        };
      }
      if (!suppressLeftGridCol.has(ci) && ((leftCulled && !beforeIsRight) || mergedBorder.left?.style)) {
        mergedBorder = {
          ...mergedBorder, left: sharedEdge(mergedBorder.left, cf.border?.left, rowIndex, colIndex - 1, 'right', true),
        };
      }
      // The neighbours to the right and below draw their own edges; only what a
      // conditional format gives or clears there reaches this cell's. Those
      // that a scrolled frozen pane leaves out draw none.
      const right = mergeInfo?.right ?? colIndex, bottom = mergeInfo?.bottom ?? rowIndex;
      if (formatsEdges && mergedBorder.right?.style) {
        mergedBorder = {
          ...mergedBorder,
          right: sharedEdge(
            mergedBorder.right, cf.border?.right, rowIndex, right + 1, 'left', right >= colIndices[numCols - 1]),
        };
      }
      if (formatsEdges && mergedBorder.bottom?.style) {
        mergedBorder = {
          ...mergedBorder,
          bottom: sharedEdge(
            mergedBorder.bottom, cf.border?.bottom, bottom + 1, colIndex, 'top', bottom >= rowIndices[numRows - 1]),
        };
      }
      const drawArrow = rc.autoFilterCells.has(key);
      // The AutoFilter arrow paints above the cell border, whether this runs
      // deferred (non-merged) or inline (merged anchor).
      const paintArrow = () => {
        if (drawArrow) drawAutoFilterArrow(ctx, cx, cy, cw, cellH);
      };

      if (mergeInfo) {
        // Merged anchors draw their (full-span) border above all gridlines —
        // see `mergeBorderTasks`. Snapshot the per-iteration `let` binding
        // (`mergedBorder` is reassigned by the conflict-resolution above) so
        // the deferred closure draws the value as of *this* anchor; cx/cy/cellW/
        // cellH are already block `const` and safe to capture directly. The
        // arrow paints inline (pass 1) here, below the deferred merge border.
        const mb = mergedBorder;
        mergeBorderTasks.push(() => strokeBorder(ctx, mb, cx, cy, cellW, cellH, dpr));
        paintArrow();
      } else {
        // Non-merged borders are deferred to pass 2 (after every fill) so a
        // later neighbour's fill can never over-paint this cell's edges. The
        // arrow rides in the SAME closure, after the border.
        const mb = mergedBorder;
        borderTasks.push(() => {
          strokeBorder(ctx, mb, cx, cy, cellW, cellH, dpr);
          paintArrow();
        });
      }

      if (!cell) continue;
      const unfitted = formatCellValueWithColor(cell, styles, cf.numFmt, rc.worksheet.date1904, numFmtIndex ??= indexStyleNumFmts(styles.numFmts), rc.regionalFormat);
      if (!unfitted.text || (unfitted.text === '0' && rc.worksheet.showZeros === false)) continue;
      if (cf.hideValue) {
        textTasks.push(() => paintCellIcon(ctx, cf.iconSet, cx, cy, cellW, cellH, cellIconPad(cf.iconSet, font.size, cs), xf, true));
        continue;
      }

      textTasks.push(() => {
      // CF is the top layer: a matched rule's toggle, on or off, overrides
      // the cell, table and PivotTable formatting beneath it (CfResult).
      const fontForDraw = layeredCellFont(font, cf, styleFormat);
      const fontCss = ctx.font = buildFont(ctx, fontForDraw, cs, cjkFallback, unfitted.text);
      const hyperlinkUrl = rc.hyperlinkMap.get(key);
      // Colour precedence: hyperlink > conditional-formatting font colour >
      // number-format section colour ([Red] etc., §18.8.30) > Table /
      // PivotTable style colour > the cell's own font colour (a cell's own
      // colour beats the style's; see styleFontColor).
      const tableFontColor = styleFontColor(styleFormat, xf);
      const textColor = hyperlinkUrl
        ? '#0563C1'
        : (cf.fontColor ?? unfitted.color ?? tableFontColor ?? font.color);
      ctx.fillStyle = textColor ? hexToRgba(textColor) : '#000000';

      const paddingX = 3;
      const paddingY = 2;
      const isNumeric = cell.value.type === 'number';
      const alignH = cellHorizontalAlignment(cell, xf, unfitted);
      const alignV = xf.alignV ?? 'bottom';
      const indent = cellInsets(ctx, xf, alignH, cellIndentPx(ctx, rc.worksheet, xf, cs), unfitted);
      // IconSet: reserve space on the left for the icon
      const iconPad = cellIconPad(cf.iconSet, font.size, cs);
      const leftPad = paddingX + indent.left + iconPad;
      // The cell less the indent of a right-aligned value: what its text is
      // placed in.
      const textCellW = cellW - indent.right;

      // ECMA-376 §18.18.40 ST_HorizontalAlignment value `centerContinuous`:
      // text is centered across the **selection range** — the leftmost cell
      // with content + adjacent empty cells to the right that also carry
      // `centerContinuous`. Cells stay independent (unlike merge), but the
      // centering uses the combined width. Walk right collecting empty
      // centerContinuous neighbours so we know how wide to center over.
      let centerContinuousW = cellW;
      let centerContinuousLastCi = ci;
      if (alignH === 'centerContinuous' && !mergeInfo) {
        for (let oci = ci + 1; oci < numCols && colIndices[oci] <= rc.selectionLastCol; oci++) {
          const adjKey = `${rowIndex}:${colIndices[oci]}`;
          if (mergeSkipSet.has(adjKey) || mergeAnchorMap.has(adjKey)) break;
          const adjCell = cellMap.get(adjKey);
          if (adjCell && adjCell.value.type !== 'empty') break;
          const adjStyleIndex = effectiveCellStyleIndex(
            rc.worksheet, adjCell, colIndices[oci],
          );
          const adjXf = resolveXf(styles, adjStyleIndex).xf;
          if (adjXf.alignH !== 'centerContinuous') break;
          centerContinuousW += colWidths[oci];
          centerContinuousLastCi = oci;
        }
        if (rc.selectionWidth) centerContinuousW = rc.selectionWidth(rowIndex, colIndex);
      }
      const centerContinuousX = rc.rtl
        ? cx - (centerContinuousW - cellW)
        : cx;

      // A General number shortens to the width its alignment gives the text
      // (merged cells use the merged width, centerContinuous its range) rather
      // than being clipped (issue #2179).
      const fit = fitNumberToCell(
        ctx, rc, cell, unfitted, xf, fontForDraw, fontCss, alignH,
        alignH === 'centerContinuous' ? centerContinuousW : cellW, iconPad, indent.authored,
        cjkFallback,
      );
      const formatted = fit.formatted;
      // The value as it paints: one line unless it breaks lines. Every
      // measurement below and every paint use this one form and font
      // (symbol-encoded faces, symbol-paint.ts).
      const breaksLines = cellBreaksLines(cell, xf);
      const isStacked = xf.textRotation === 255;
      const keepsLineFeeds = breaksLines || isStacked;
      const text = keepsLineFeeds ? formatted.text : unwrappedLineText(formatted.text);
      const painted = cellSymbolPaint(ctx, fontForDraw, text, cs, cjkFallback);
      const paintFont = painted.font;
      const paintText = painted.text;
      if (paintFont !== fontForDraw) ctx.font = buildFont(ctx, paintFont, cs, cjkFallback, paintText);
      // Rich runs take the table style's font color by the measured run rule
      // (richRunsWithTableColor), in their painted form; runs in a
      // symbol-encoded face are measured run by run (symbolRichRuns).
      const tableRunColor = tableRunFontColor(styleFormat, xf);
      const rawRuns = paintedCellRuns(cell, keepsLineFeeds);
      const richBaseFont = tableRunColor != null ? { ...fontForDraw, color: tableRunColor } : fontForDraw;
      const colouredRuns = rawRuns && richRunsWithTableColor(rawRuns, tableRunColor);
      // A plain value in two faces paints as runs of the cell font, in the
      // value's colour, a hyperlink underlined as the plain path draws it.
      const plainRunBase: CellFont = { ...fontForDraw, color: textColor,
        underline: fontForDraw.underline || !!hyperlinkUrl };
      const symbolRuns = symbolRichRuns(ctx, colouredRuns, richBaseFont, cs, cjkFallback, painted);
      const runBase = symbolRuns && !colouredRuns?.length ? plainRunBase : richBaseFont;
      let runs = symbolRuns ?? colouredRuns;
      const symbolSegments = symbolRuns && richRunSegments(ctx, symbolRuns, runBase, cs, cjkFallback);
      const valueWidth = () => symbolSegments
        ? symbolSegments.reduce((sum, seg) => sum + seg.width, 0)
        : ctx.measureText(paintText).width;

      // Text overflow into adjacent empty cells is observed Excel display
      // behavior when `wrapText=false`; OOXML persists the cell's alignment
      // and wrapping state but does not specify this paint-time spill rule.
      // Left-aligned text flows rightward, right-aligned flows leftward, and
      // centered text splits evenly. We only extend the clip rect; the text
      // itself is still drawn once.
      // Stops at merge-cell boundaries, non-empty cells, and iconSet-left
      // overrun (since an icon sits inside this cell's left padding).
      let drawX = alignH === 'centerContinuous' ? centerContinuousX : cx;
      let drawW = alignH === 'centerContinuous' ? centerContinuousW : cellW;
      // Excel only overflows text into adjacent empty cells; numeric values
      // that don't fit are rendered as "####" (they never spill). A value
      // that breaks lines stays in its cell.
      // centerContinuous overflows symmetrically across the
      // selection range — text stays centered on the original range, but the
      // clip rect extends into adjacent empty cells when the text is wider.
      if (!mergeInfo && !breaksLines && !xf.textRotation && !isNumeric) {
        const textW = valueWidth();
        const isCenterCont = alignH === 'centerContinuous';
        const textPx = isCenterCont ? textW + paddingX * 2 : textW + leftPad + paddingX + indent.right;
        const containerW = isCenterCont ? centerContinuousW : cellW;
        if (textPx > containerW) {
          const overflow = textPx - containerW;
          let extendRight = 0;
          let extendLeft = 0;
          if (alignH === 'right') {
            extendLeft = overflow;
          } else if (alignH === 'center' || isCenterCont) {
            extendLeft = overflow / 2;
            extendRight = overflow / 2;
          } else {
            extendRight = overflow;
          }
          // Resolve the logical range to its physical outside neighbours once.
          // In an RTL sheet (§18.3.1.87), increasing column indices move left,
          // so the range's physical right edge is `ci` and its physical left
          // edge is `centerContinuousLastCi`.
          const physicalRightStep = rc.rtl ? -1 : 1;
          const physicalRightStartOci = rc.rtl
            ? ci - 1
            : centerContinuousLastCi + 1;
          const physicalLeftStep = rc.rtl ? 1 : -1;
          const physicalLeftStartOci = rc.rtl
            ? centerContinuousLastCi + 1
            : ci - 1;
          if (extendRight > 0) {
            let budget = extendRight;
            for (let oci = physicalRightStartOci;
              oci >= 0 && oci < numCols && budget > 0;
              oci += physicalRightStep) {
              const adjKey = `${rowIndex}:${colIndices[oci]}`;
              if (mergeSkipSet.has(adjKey) || mergeAnchorMap.has(adjKey)) break;
              const adjCell = cellMap.get(adjKey);
              if (adjCell && adjCell.value.type !== 'empty') break;
              drawW += colWidths[oci];
              budget -= colWidths[oci];
            }
          }
          if (extendLeft > 0) {
            let budget = extendLeft;
            for (let oci = physicalLeftStartOci;
              oci >= 0 && oci < numCols && budget > 0;
              oci += physicalLeftStep) {
              const adjKey = `${rowIndex}:${colIndices[oci]}`;
              if (mergeSkipSet.has(adjKey) || mergeAnchorMap.has(adjKey)) break;
              const adjCell = cellMap.get(adjKey);
              if (adjCell && adjCell.value.type !== 'empty') break;
              drawX -= colWidths[oci];
              drawW += colWidths[oci];
              budget -= colWidths[oci];
            }
          }
        }
      }

      // ECMA-376 §18.18.40 horizontal alignment:
      // - `fill`: repeat the cell content until the cell fills horizontally.
      //   We resolve to the repeated string here; layout is then standard
      //   left-aligned.
      // - `distributed`: distribute characters evenly across the cell width
      //   so the first char hugs the left edge and the last hugs the right.
      //   Implemented via Canvas `letterSpacing` (a string CSS length).
      // - `justify`: full-line justification. Multi-line distribution would
      //   need the wrap engine; for the single-line case we fall back to
      //   `distributed` if the text is short, else left-aligned (matches
      //   what Excel does when justify cannot expand a one-line string).
      // Anything we don't recognise falls through to left-align (general).
      let drawText = text;
      let letterSpacingPx = 0;
      if (alignH === 'fill' && !isNumeric && text.length > 0) {
        const innerW = Math.max(1, cellW - paddingX * 2);
        const oneW = valueWidth();
        if (oneW > 0 && oneW < innerW) {
          const reps = Math.max(1, Math.floor(innerW / oneW));
          drawText = text.repeat(reps);
          if (symbolRuns) runs = Array.from({ length: reps }, () => symbolRuns).flat();
        }
      }
      if (alignH === 'distributed' || (alignH === 'justify' && !breaksLines)) {
        const innerW = Math.max(1, cellW - paddingX * 2);
        const naturalW = symbolSegments ? valueWidth() : ctx.measureText(painted.paint(drawText)).width;
        // One gap per authored character: a converted symbol may carry VS15.
        const gaps = Math.max(1, [...drawText].length - 1);
        if (naturalW < innerW) {
          letterSpacingPx = Math.max(0, (innerW - naturalW) / gaps);
        }
      }

      let textX: number;
      let textAlign: CanvasTextAlign;
      if (alignH === 'right') {
        textX = cx + textCellW - paddingX;
        textAlign = 'right';
      } else if (alignH === 'center') {
        textX = cx + cellW / 2;
        textAlign = 'center';
      } else if (alignH === 'centerContinuous') {
        // Center on the original selection range; drawX/drawW already covers
        // the range (and any overflow extension into empty neighbours).
        textX = centerContinuousX + centerContinuousW / 2;
        textAlign = 'center';
      } else if (alignH === 'distributed' || (alignH === 'justify' && !breaksLines)) {
        // Distribute characters evenly: first hugs left edge, last hugs right.
        textX = cx + paddingX;
        textAlign = 'left';
      } else {
        textX = cx + leftPad;
        textAlign = 'left';
      }

      const rotation = xf.textRotation ?? 0;
      const isRotated = rotation > 0 && !isStacked;

      const reportTextRun = (): void => {
        if (formatted.text && rc.textRuns) {
          const owned = colIndex >= rc.textRunPane.first && colIndex <= rc.textRunPane.last;
          const runs = owned ? rc.textRuns.owned : rc.textRuns.foreign;
          if (!runs.has(key)) {
            runs.set(key, {
              sheetName: rc.worksheet.name,
              cellRef: formatA1(rowIndex, colIndex),
              // The value keeps the line feeds that an unwrapped cell does not paint.
              text: formatted.text,
              x: owned ? cx : mirrorX(ltrCx + rc.textRunPane.ownerShiftX, cellW),
              y: cy,
              width: cellW,
              height: cellH,
              row: rowIndex,
              col: colIndex,
            });
          }
        }
      };

      // Draw icon set icon (before text clip block)
      paintCellIcon(ctx, cf.iconSet, cx, cy, cellW, cellH, iconPad, xf);

      ctx.save();
      ctx.beginPath();
      ctx.rect(drawX, cy, drawW, cellH);
      ctx.clip();

      if (formatted.fill) {
        drawHashFill(ctx, cx, cy, cellW, cellH, alignV, fontForDraw, cs, rc.canvasW, cjkFallback, fit.hashCount === undefined
          ? undefined : { count: fit.hashCount, x: drawX, width: drawW, iconW: iconPad });
        ctx.restore();
        // A number too wide for its cell is still the cell's text.
        if (!unfitted.fill) reportTextRun();
        return;
      }

      // Stacked text (textRotation=255), stacked-text.ts
      if (isStacked) {
        const stackedRuns = symbolRuns ?? colouredRuns;
        const rich = stackedRuns !== undefined && stackedRuns.length > 0;
        drawStackedText(
          ctx, stackedSlots(ctx, rich ? paintedSlots(stackedRuns, runBase) : plainSlots(text, painted, textColor)),
          stackedBreaks(cell, xf),
          { x: alignH === 'centerContinuous' ? centerContinuousX : cx, y: cy,
            width: alignH === 'centerContinuous' ? centerContinuousW : cellW, height: cellH,
            alignH: xf.alignH ?? 'general', alignV, leftPad: paddingX + iconPad, paddingX, paddingY,
            ...stackedRoom(ctx, rc, xf, cs, rowIndex, mergeInfo?.bottom ?? rowIndex) },
          cs, rich ? cf.fontColor : undefined, cjkFallback,
        );
        ctx.restore();
        return;
      }

      // Rotated text: translate to cell center, rotate, draw, restore
      if (isRotated) {
        const angleRad = rotation <= 90
          ? -(rotation * Math.PI / 180)
          : ((rotation - 90) * Math.PI / 180);
        ctx.translate(cx + cellW / 2, cy + cellH / 2);
        ctx.rotate(angleRad);
        if (symbolSegments) {
          const total = symbolSegments.reduce((sum, seg) => sum + seg.width, 0);
          const { needBidi, baseRtl } = resolveCellBidi(xf.readingOrder, symbolSegments.map((seg) => seg.text).join(''));
          drawResolvedRichLine(ctx, symbolSegments, -total / 2, 0, 'middle', cs, dpr,
            { fontColor: cf.fontColor, needBidi, baseRtl }, cjkFallback);
          ctx.restore();
          return;
        }
        ctx.textAlign = 'center';
        ctx.textBaseline = 'middle';
        ctx.fillText(paintText, 0, 0);
        ctx.restore();
        return;
      }

      const cellGeom: RichCellGeom = {
        alignH, alignV, cx, cy, cellW: textCellW, cellH, leftPad, paddingX, paddingY,
        lineFeedsOnly: breaksAtLineFeedsOnly(cell, xf),
      };
      let shrunk = false;
      if (shrinksToFit(cell, xf)) {
        shrunk = shrinkToCell(ctx, valueWidth(), textCellW - leftPad - paddingX, textX, cellGeom);
      } else if (!text.includes('\n')) {
        // A number the width test shows, painted wider than its cell.
        condenseToCell(ctx, fit.shownAdvance, numberPaintRoom(alignH, drawW - indent.right, leftPad - paddingX, paddingX), textX);
      }

      ctx.textAlign = textAlign;
      // ECMA-376 §18.18.39 distributed / §18.18.40 readingOrder. Canvas
      // `letterSpacing` (CSS length string, supported in modern browsers)
      // implements distributed by stretching the gap between glyphs;
      // `direction` flips the writing direction for RTL languages.
      if (letterSpacingPx > 0) {
        try { (ctx as CanvasRenderingContext2D & { letterSpacing: string }).letterSpacing = `${letterSpacingPx}px`; } catch { /* ignore */ }
      }
      // §18.8.1 readingOrder: 1 = LTR, 2 = RTL, 0/absent = Context (first
      // strong character decides). Always set the direction explicitly — the
      // previous explicit-only ladder leaked the prior cell's direction into
      // Context cells.
      try {
        (ctx as CanvasRenderingContext2D & { direction: 'ltr' | 'rtl' }).direction =
          cellBaseRtl(xf.readingOrder, paintText) ? 'rtl' : 'ltr';
      } catch { /* ignore */ }

      // Rich text: draw each run with its own font.
      const richRuns = runs?.length ? runs : undefined;
      // A value painted as runs because of a symbol face keeps the plain
      // path's centerContinuous geometry: centred across its selection range.
      const runGeom = symbolRuns && alignH === 'centerContinuous'
        ? { ...cellGeom, alignH: 'center', cx: centerContinuousX, cellW: centerContinuousW }
        : cellGeom;

      if (breaksLines && richRuns) {
        // Rich text with wrapping — shared with the off-screen pre-pass.
        drawWrappedRichText(
          ctx, richRuns, runBase,
          runGeom,
          cs, dpr, { fontColor: cf.fontColor, readingOrder: xf.readingOrder }, cjkFallback
        );
      } else if (xf.wrapText) {
        drawWrappedPlainText(
          ctx,
          paintText,
          textX,
          paintFont,
          cellGeom,
          cs,
        );
      } else if (richRuns) {
        // Non-wrap rich text: per-run fonts on one alignV-anchored line. The
        // shared helper keeps this in-viewport path and the off-screen-anchor
        // pre-pass identical.
        drawNonWrapRichText(
          ctx, richRuns, runBase,
          runGeom,
          cs, dpr, { fontColor: cf.fontColor, readingOrder: xf.readingOrder }, cjkFallback
        );
      } else {
        // ECMA-376 §18.4.14 vertAlign / ST_VerticalAlignRun §22.9.2.17 —
        // cell-level super/subscript: render the glyphs at ~65% size, shifted
        // off the baseline. §18.4.14 mandates the size reduction; the exact
        // ratio/offset is implementation-defined.
        const cellVertAlign = paintFont.vertAlign;
        const drawFont: CellFont = cellVertAlign
          ? { ...paintFont, size: paintFont.size * 0.65 }
          : paintFont;
        if (cellVertAlign) {
          ctx.font = buildFont(ctx, drawFont, cs, cjkFallback, paintText);
        }
        const lineFeeds = breaksLines && paintText.includes('\n');
        const { baseline, textY } = singleLineVerticalAnchor(cellGeom);
        ctx.textBaseline = lineFeeds ? 'top' : baseline;
        const vaYShift = scriptShiftPx(ctx, cellVertAlign, vMetricPx(font.size, cs));

        // Measure once for both underline and strike
        let overlayMetrics: TextMetrics | null = null;
        const measureOverlay = () => overlayMetrics ??= ctx.measureText(paintText);
        const overlayX = () => {
          const tW = shrunk ? measureOverlay().width
            : Math.min(measureOverlay().width, drawW - indent.right - leftPad - paddingX);
          return {
            x: alignH === 'right' ? cx + textCellW - paddingX - tW
              : alignH === 'center' ? cx + cellW / 2 - tW / 2
              : cx + leftPad,
            width: tW,
          };
        };
        const sizePx = vMetricPx(drawFont.size, cs);

        if (fontForDraw.underline || hyperlinkUrl) {
          const { x: ux, width: tW } = overlayX();
          const uy = (alignV === 'top'
            ? cy + paddingY + sizePx + 1
            : alignV === 'center'
              ? cy + cellH / 2 + Math.round(sizePx * 0.55)
              : cy + cellH - paddingY + 1) + vaYShift;
          const stroke = hyperlinkUrl ? '#0563C1' : (textColor ? hexToRgba(textColor) : '#000000');
          const dbl = fontForDraw.underlineStyle === 'double' || fontForDraw.underlineStyle === 'doubleAccounting';
          drawTextDecoLine(ctx, ux, ux + tW, uy, stroke, dbl, dpr);
        }
        if (fontForDraw.strike) {
          const { x: sx, width: tW } = overlayX();
          // Strike line sits roughly at the x-height mid-line (~45% up from baseline)
          const syBase = (alignV === 'top'
            ? cy + paddingY + Math.round(sizePx * 0.5)
            : alignV === 'center'
              ? cy + cellH / 2
              : cy + cellH - paddingY - Math.round(sizePx * 0.35)) + vaYShift;
          const sy = syBase + crispOffset(syBase, 0.5, dpr);
          ctx.save();
          ctx.strokeStyle = textColor ? hexToRgba(textColor) : '#000000';
          ctx.lineWidth = 0.5;
          ctx.beginPath(); ctx.moveTo(sx, sy); ctx.lineTo(sx + tW, sy); ctx.stroke();
          ctx.restore();
        }
        if (lineFeeds) {
          // A plain text of explicit breaks without Wrap Text (an
          // OpenDocument cell of paragraphs): its lines, in the cell's font
          // as resolved above. The cell-level super/subscript size and
          // shift apply to every line; the underline and strike above are
          // drawn once, as for one line.
          const lines = paintText.split('\n');
          const lineH = vMetricPx(font.size, cs, 1.2);
          const totalTextH = lines.length * lineH;
          const startY = alignV === 'top' ? cy + paddingY
            : alignV === 'center' ? cy + (cellH - totalTextH) / 2
            : cy + cellH - totalTextH - paddingY;
          for (let li = 0; li < lines.length; li++) {
            ctx.fillText(lines[li], textX, startY + li * lineH + vaYShift);
          }
        } else {
          ctx.fillText(painted.paint(drawText), textX, textY + vaYShift);
        }
      }

      // ECMA-376 §18.4.6 / §18.4.3 furigana: when the cell opts in (`ph="1"`)
      // and its String Item carries phonetic runs, stamp the reading across the
      // top of the cell over the base glyphs. Drawn inside the cell clip (so an
      // over-tall reading clips like Excel) and skipped for stacked/rotated
      // text (which return early above) and values with a line feed
      // (furigana over wrapped lines is not a shape Excel produces for
      // phonetic cells, and the phonetic runs index the value with its line
      // feeds). `baseLeftX` follows where the base text is drawn:
      // left/general anchors at the text start; center/right shift by the
      // measured base width.
      const phRuns = cell.value.type === 'text' ? cell.value.phoneticRuns : undefined;
      if (cell.showPhonetic && phRuns && phRuns.length > 0 && !formatted.text.includes('\n')) {
        const baseFontStr = buildFont(ctx, paintFont, cs, cjkFallback, paintText);
        const baseTextW = symbolSegments ? valueWidth() : measureInFont(ctx, paintText, baseFontStr);
        let baseLeftX: number;
        if (alignH === 'right') baseLeftX = cx + textCellW - paddingX - baseTextW;
        else if (alignH === 'center') baseLeftX = cx + cellW / 2 - baseTextW / 2;
        else baseLeftX = cx + leftPad;
        const phColor = textColor ? hexToRgba(textColor) : '#000000';
        drawPhoneticBand(
          ctx,
          phRuns,
          cell.value.type === 'text' ? cell.value.phoneticPr : undefined,
          text,
          baseFontStr,
          styles,
          baseLeftX,
          cy,
          cs,
          phColor, cjkFallback,
          symbolRuns ? phoneticSlotMeasure(ctx, symbolRuns, runBase, cs, cjkFallback)
            : (value) => measureInFont(ctx, painted.paint(value), baseFontStr),
        );
      }

      ctx.restore();

      reportTextRun();
      });
    }
  }

  // Two-pass flush. Pass 1 (the grid loop above) laid down every cell fill and
  // the gray sheet gridlines; pass 2 paints all styled borders on top, so no
  // fill can ever over-paint a neighbour's shared edge (the bug this removes).
  // Order within pass 2: non-merged borders first (they were inline = earlier
  // in the old per-cell path), then merged-anchor borders (always deferred =
  // later), then text last (stays on top of every border). This preserves the
  // prior gridline < non-merged border < merged border < text z-order.
  for (const task of borderTasks) task();

  for (const task of mergeBorderTasks) task();

  for (const task of textTasks) task();

  ctx.restore();
}

/** The indent of a stacked value in rows `top` to `bottom`, and the height its
 *  columns have room in (drawStackedText). */
function stackedRoom(
  ctx: CanvasRenderingContext2D, rc: RenderContext, xf: CellXf, cs: number, top: number, bottom: number,
): { indent: number; unzoomedHeight: number } {
  const indent = stackedIndentPx(xf, cellIndentPx(ctx, rc.worksheet, xf, 1));
  const row = rc.unzoomedRowAxis;
  return { indent: indent * cs, unzoomedHeight: row.offsetOf(bottom + 1) - row.offsetOf(top) - indent };
}

// ────────────────────────────────────────────────────────────────
// Main render function
// ────────────────────────────────────────────────────────────────
export function renderViewport(
  ctx: CanvasRenderingContext2D,
  worksheet: Worksheet,
  styles: Styles,
  viewport: ViewportRange,
  opts: RenderViewportOptions = {},
  cjkFallback?: CjkLang,
): void {
  bindXlsxCanvasFonts(ctx, worksheet, opts.installedFontFamilies, opts.fontSources, opts.symbolFaces);
  pinXlsxGridGeometry(worksheet, opts.authoritativeMdw);
  const dpr = opts.dpr ?? 1;
  const cs = opts.cellScale ?? 1;
  const chartSheet = worksheet.isChartSheet === true;
  // Resolve MDW once per render — workbook-wide value derived from the
  // default font, `<fonts>[0]` (ECMA-376 §18.3.1.13).
  const geometry = getGridGeometryForWorksheet(worksheet);
  const mdw = geometry.maximumDigitWidth;
  const canvasW = ctx.canvas.width / dpr;
  const canvasH = ctx.canvas.height / dpr;

  ctx.clearRect(0, 0, canvasW, canvasH);
  ctx.fillStyle = '#ffffff';
  ctx.fillRect(0, 0, canvasW, canvasH);

  // Scaled pixel helper: apply cellScale to all cell/header dimensions
  const sp = (px: number) => Math.round(px * cs);
  // Chart sheets have no worksheet grid or row/column headers. Their DrawingML
  // absolute anchors are measured from the chart-sheet canvas origin.
  const hw = chartSheet ? 0 : sp(HEADER_W);  // scaled header column width
  const hh = chartSheet ? 0 : sp(HEADER_H);  // scaled header row height

  // Viewport rows and columns are 1-based. The grid bands already clamp a
  // start below 1 to the first row/column; clamp it once here so anchored
  // drawings (positioned from the same start) stay registered with the grid
  // instead of shifting by one default column width / row height.
  const { rows: numRows, cols: numCols } = viewport;
  const startRow = Math.max(1, Math.trunc(viewport.row) || 1);
  const startCol = Math.max(1, Math.trunc(viewport.col) || 1);
  const scrollOffsetX = (opts.scrollOffsetX ?? 0) * cs;
  const scrollOffsetY = (opts.scrollOffsetY ?? 0) * cs;
  const { col: colAxis, row: rowAxis } = geometry.axesAtScale(cs);
  // A freeze count may legally cover the entire worksheet. Only materialize
  // bands that can reach this canvas; the last one may extend past the edge and
  // naturally reduces the scrollable quadrant to zero.
  const frozenColBands = colAxis.bandsToCover(
    1,
    chartSheet ? 0 : (opts.freezeCols ?? 0),
    Math.max(0, canvasW - hw),
  );
  const frozenRowBands = rowAxis.bandsToCover(
    1,
    chartSheet ? 0 : (opts.freezeRows ?? 0),
    Math.max(0, canvasH - hh),
  );
  const endRow = Math.min(1_048_576, startRow + numRows - 1);
  const endCol = Math.min(16_384, startCol + numCols - 1);
  const frame: SheetFrame = {
    cols: {
      axis: colAxis,
      // Ownership follows the authored freeze: columns frozen but beyond the
      // canvas still belong to the frozen pane.
      lead: { first: 1, bands: frozenColBands, last: chartSheet ? 0 : Math.max(0, Math.trunc(opts.freezeCols ?? 0)) },
      first: startCol, last: endCol, bands: colAxis.bandsToCover(startCol, endCol),
      scrollOffset: scrollOffsetX, origin: hw, length: canvasW,
    },
    rows: {
      axis: rowAxis,
      lead: { first: 1, bands: frozenRowBands, last: chartSheet ? 0 : Math.max(0, Math.trunc(opts.freezeRows ?? 0)) },
      first: startRow, last: endRow, bands: rowAxis.bandsToCover(startRow, endRow),
      scrollOffset: scrollOffsetY, origin: hh, length: canvasH,
    },
    unzoomedRowAxis: geometry.row, cs, dpr, mdw, pixel: 1,
  };
  paintSheetFrame(ctx, worksheet, styles, frame, opts, cjkFallback);
  const frozenW = frozenColBands.reduce((s, { size }) => s + size, 0);
  const frozenH = frozenRowBands.reduce((s, { size }) => s + size, 0);

  // ── Row/col headers (drawn last, always on top) ──────────────
  if (!chartSheet) {
    renderHeaders(ctx, canvasW, canvasH,
      startRow, startCol, numRows, numCols,
      frame.cols.bands.map(({ size }) => size), frame.rows.bands.map(({ size }) => size),
      frame.cols.bands.map(({ index }) => index), frame.rows.bands.map(({ index }) => index),
      scrollOffsetX, scrollOffsetY,
      frozenColBands.map(({ size }) => size), frozenRowBands.map(({ size }) => size),
      frozenColBands.map(({ index }) => index), frozenRowBands.map(({ index }) => index),
      frozenW, frozenH,
      hw, hh, cs, dpr,
      opts.selectedRowRange ?? null,
      opts.selectedColRange ?? null,
      worksheet.rightToLeft === true,
      opts.chromeColors,
    );
  }

  // ── Freeze pane separator lines ──────────────────────────────
  // RTL mirrors the vertical freeze divider to the left edge of the frozen
  // band (which now anchors at the right). The horizontal divider is
  // unaffected by the x-mirror but its row-header end moves to the right.
  const rtl = worksheet.rightToLeft === true;
  // crispOffset snaps the 0.5-px divider onto the device grid (same convention
  // as gridlines/headers). A fixed 0.5/dpr offset blurred at even device
  // widths (e.g. dpr=3).
  const scrollAreaX = hw + frozenW;
  const scrollAreaY = hh + frozenH;
  if (frozenRowBands.length > 0) {
    ctx.save();
    ctx.strokeStyle = FREEZE_LINE_COLOR;
    ctx.lineWidth = 0.5;
    ctx.beginPath();
    const dy = scrollAreaY + crispOffset(scrollAreaY, 0.5, dpr);
    // Excel carries the separator through the row-number header so the frozen
    // boundary stays visible at the left (LTR) or right (RTL) edge as well as
    // across the cell area.
    ctx.moveTo(0, dy);
    ctx.lineTo(canvasW, dy);
    ctx.stroke();
    ctx.restore();
  }
  if (frozenColBands.length > 0) {
    ctx.save();
    ctx.strokeStyle = FREEZE_LINE_COLOR;
    ctx.lineWidth = 0.5;
    ctx.beginPath();
    // Divider sits between the frozen band and the scroll band. In LTR that
    // is at scrollAreaX = hw + frozenW; mirrored that becomes
    // canvasW - scrollAreaX.
    const dividerBase = rtl ? canvasW - scrollAreaX : scrollAreaX;
    const dividerX = dividerBase + crispOffset(dividerBase, 0.5, dpr);
    ctx.moveTo(dividerX, hh);
    ctx.lineTo(dividerX, canvasH);
    ctx.stroke();
    ctx.restore();
  }
}

/** Paint the cells, drawings and slicers of a frame, without the chrome around
 *  them. The caller has bound the fonts of the canvas (bindXlsxCanvasFonts). */
export function paintSheetFrame(
  ctx: CanvasRenderingContext2D,
  worksheet: Worksheet,
  styles: Styles,
  frame: SheetFrame,
  opts: RenderViewportOptions = {},
  cjkFallback?: CjkLang,
): void {
  const regionalFormat = opts.regionalFormat ?? resolveRegionalFormat();
  const chartSheet = worksheet.isChartSheet === true;
  const { cs, dpr, mdw, page } = frame;
  const { axis: colAxis, lead: leadCols, first: startCol, scrollOffset: scrollOffsetX, origin: hw, length: canvasW } = frame.cols;
  const { axis: rowAxis, lead: leadRows, first: startRow, scrollOffset: scrollOffsetY, origin: hh, length: canvasH } = frame.rows;
  const freezeRows = leadRows.bands.at(-1)?.index ?? 0;
  const freezeCols = leadCols.bands.at(-1)?.index ?? 0;

  const frozenColIndices = leadCols.bands.map(({ index }) => index);
  const frozenRowIndices = leadRows.bands.map(({ index }) => index);
  const frozenColWidths = leadCols.bands.map(({ size }) => size);
  const frozenRowHeights = leadRows.bands.map(({ size }) => size);
  const frozenW = frozenColWidths.reduce((s, w) => s + w, 0);
  const frozenH = frozenRowHeights.reduce((s, h) => s + h, 0);
  const scrollColIndices = frame.cols.bands.map(({ index }) => index);
  const scrollRowIndices = frame.rows.bands.map(({ index }) => index);
  const scrollRowHeights = frame.rows.bands.map(({ size }) => size);

  // ── Viewport-independent lookups (memoized per Worksheet) ────
  const {
    cellMap, cfContext, mergeSkipSet, autoFilterCells,
    hyperlinkMap, commentCells, structuredStyleMap, sparklineMap,
    nonEmptyColsByRow,
  } = getSheetRenderCache(worksheet, styles);
  beginCfPass(cfContext);
  // A cell is asked for its format as itself, as the neighbour of an edge, as
  // the source of spilling text and in each pane it reaches.
  const cfResults = new Map<string, CfResult>();
  const cfOf = (row: number, col: number): CfResult => {
    const key = `${row}:${col}`;
    let result = cfResults.get(key);
    if (!result) cfResults.set(key, result = evaluateCf(cellMap.get(key), row, col, cfContext, styles.dxfs ?? []));
    return result;
  };

  // Merge anchor sizes are cellScale-scaled, so they stay per-frame.
  const mergeAnchorMap = new Map<string, { totalW: number; totalH: number; right: number; bottom: number }>();
  const mergeAnchorIdentity = coordinateIndexIdentity(
    worksheet,
    'worksheet-merge-anchor-index',
    'index-merge-anchor-coordinates',
  );
  for (const mc of worksheet.mergeCells ?? []) {
    const totalW = colAxis.offsetOf(mc.right + 1) - colAxis.offsetOf(mc.left);
    const totalH = rowAxis.offsetOf(mc.bottom + 1) - rowAxis.offsetOf(mc.top);
    setCoordinateIndexValue(
      mergeAnchorMap,
      `${mc.top}:${mc.left}`,
      { totalW, totalH, right: mc.right, bottom: mc.bottom },
      mergeAnchorIdentity,
    );
  }

  // Keep off-screen value cells alive only when their actual unwrapped text
  // paint bounds cross into the visible scrollable band. The ordinary
  // scrollColBands remain unchanged for headers and viewport bookkeeping;
  // renderScrollColBands add only the measured spill anchors and the empty
  // columns through which they paint.
  const visibleStartCol = scrollColIndices[0] ?? startCol;
  const visibleEndCol = scrollColIndices.at(-1) ?? frame.cols.last;
  const overflowRows = [...new Set([...frozenRowIndices, ...scrollRowIndices])];
  const selections = page?.selections(worksheet, styles);
  const textOverscan = virtualizedTextOverflowOverscan(
    ctx,
    worksheet,
    styles,
    cellMap,
    nonEmptyColsByRow,
    cfOf,
    structuredStyleMap,
    mergeAnchorMap,
    colAxis,
    rowAxis,
    overflowRows,
    visibleStartCol,
    visibleEndCol,
    cs,
    worksheet.rightToLeft === true, cjkFallback, regionalFormat, selections?.width
  );
  const overflowOverscan = selections?.widen(textOverscan, overflowRows, visibleStartCol, visibleEndCol) ?? textOverscan;
  // The frozen pane has the same rule on its own fixed band:
  // only values to its right can reach it, through leftward or centred spill.
  const frozenTextOverscan = freezeCols > 0
    ? virtualizedTextOverflowOverscan(
      ctx,
      worksheet,
      styles,
      cellMap,
      nonEmptyColsByRow,
      cfOf,
      structuredStyleMap,
      mergeAnchorMap,
      colAxis,
      rowAxis,
      overflowRows,
      leadCols.first,
      freezeCols,
      cs,
      worksheet.rightToLeft === true, cjkFallback, regionalFormat, selections?.width
    )
    : { startCol: leadCols.first, endCol: 0, anchorKeys: new Set<string>() };
  const frozenOverflowOverscan = (freezeCols > 0
    && selections?.widen(frozenTextOverscan, overflowRows, leadCols.first, freezeCols)) || frozenTextOverscan;
  // Nothing stands left of frozen columns, but something may left of repeated ones.
  const frozenStartCol = frozenOverflowOverscan.startCol;
  const renderFrozenColBands = frozenOverflowOverscan.endCol > freezeCols || frozenStartCol < leadCols.first
    ? colAxis.bandsToCover(frozenStartCol, frozenOverflowOverscan.endCol)
    : leadCols.bands;
  const renderFrozenOffsetX = colAxis.offsetOf(leadCols.first) - colAxis.offsetOf(frozenStartCol);
  const renderFrozenColIndices = renderFrozenColBands.map(({ index }) => index);
  const renderFrozenColWidths = renderFrozenColBands.map(({ size }) => size);
  const renderScrollColBands = colAxis.bandsToCover(
    overflowOverscan.startCol,
    overflowOverscan.endCol,
  );
  const renderScrollColIndices = renderScrollColBands.map(({ index }) => index);
  const renderScrollColWidths = renderScrollColBands.map(({ size }) => size);
  const renderScrollOffsetX = scrollOffsetX
    + colAxis.offsetOf(visibleStartCol)
    - colAxis.offsetOf(overflowOverscan.startCol);

  const rc: RenderContext = {
    regionalFormat,
    worksheet, styles, cellMap, mergeAnchorMap, mergeSkipSet, cfOf,
    colWidths: renderScrollColWidths,
    rowHeights: scrollRowHeights,
    colAxis,
    rowAxis,
    unzoomedRowAxis: frame.unzoomedRowAxis,
    frozenColWidths, frozenRowHeights,
    frozenW, frozenH,
    startRow, startCol,
    cs,
    dpr,
    // Filter buttons and comment markers do not print.
    autoFilterCells: page ? new Set() : autoFilterCells,
    hyperlinkMap,
    commentCells: page ? new Set() : commentCells,
    structuredStyleMap,
    sparklineMap,
    overflowTextAnchors: overflowOverscan.anchorKeys,
    textRunPane: { first: freezeCols + 1, last: Number.POSITIVE_INFINITY, ownerShiftX: 0 },
    firstViewportCol: visibleStartCol,
    selectionLastCol: Number.POSITIVE_INFINITY,
    textRuns: opts.onTextRun ? { owned: new Map(), foreign: new Map() } : undefined,
    mdw,
    pixel: frame.pixel,
    pageLines: page,
    numberFonts: new Map(),
    rtl: worksheet.rightToLeft === true,
    canvasW,
    threeD: opts.threeD,
  };

  // Canvas areas for each quadrant
  const cellAreaX = hw;
  const cellAreaY = hh;
  const scrollAreaX = cellAreaX + frozenW;
  const scrollAreaY = cellAreaY + frozenH;
  const scrollAreaW = Math.max(0, canvasW - scrollAreaX);
  const scrollAreaH = Math.max(0, canvasH - scrollAreaY);

  // Un-mirrored canvas x of sheet offset 0 in each pane; their difference maps
  // a cell painted as cross-pane overflow back to its owning pane.
  const frozenPaneOrigin = cellAreaX - colAxis.offsetOf(leadCols.first);
  const scrollPaneOrigin = scrollAreaX - scrollOffsetX - colAxis.offsetOf(visibleStartCol);
  const scrollRc: RenderContext = {
    ...rc,
    selectionWidth: selections?.width,
    textRunPane: {
      first: leadCols.last + 1,
      last: Number.POSITIVE_INFINITY,
      ownerShiftX: frozenPaneOrigin - scrollPaneOrigin,
    },
  };
  const frozenRc: RenderContext = {
    ...rc,
    overflowTextAnchors: frozenOverflowOverscan.anchorKeys,
    textRunPane: {
      first: 1,
      last: leadCols.last,
      ownerShiftX: scrollPaneOrigin - frozenPaneOrigin,
    },
    firstViewportCol: frozenColIndices[0] ?? leadCols.first,
    selectionWidth: selections?.width,
    selectionLastCol: page ? Number.POSITIVE_INFINITY : freezeCols,
  };

  // ── Q1: frozen rows × frozen cols ───────────────────────────
  if (freezeRows > 0 && freezeCols > 0) {
    renderQuadrant(ctx, frozenRc,
      leadRows.first, frozenStartCol, renderFrozenColWidths, frozenRowHeights,
      renderFrozenColIndices, frozenRowIndices,
      renderFrozenOffsetX, 0,
      cellAreaX, cellAreaY,
      cellAreaX, cellAreaY, frozenW, frozenH, cjkFallback
    );
  }

  // ── Q2: frozen rows × scrollable cols ───────────────────────
  if (freezeRows > 0) {
    renderQuadrant(ctx, scrollRc,
      leadRows.first, overflowOverscan.startCol, renderScrollColWidths, frozenRowHeights,
      renderScrollColIndices, frozenRowIndices,
      renderScrollOffsetX, 0,
      scrollAreaX, cellAreaY,
      scrollAreaX, cellAreaY, scrollAreaW, frozenH, cjkFallback
    );
  }

  // ── Q3: scrollable rows × frozen cols ───────────────────────
  if (freezeCols > 0) {
    renderQuadrant(ctx, frozenRc,
      startRow, frozenStartCol, renderFrozenColWidths, scrollRowHeights,
      renderFrozenColIndices, scrollRowIndices,
      renderFrozenOffsetX, scrollOffsetY,
      cellAreaX, scrollAreaY,
      cellAreaX, scrollAreaY, frozenW, scrollAreaH, cjkFallback
    );
  }

  // ── Q4: scrollable rows × scrollable cols (main area) ───────
  if (!chartSheet) {
    renderQuadrant(ctx, scrollRc,
      startRow, overflowOverscan.startCol, renderScrollColWidths, scrollRowHeights,
      renderScrollColIndices, scrollRowIndices,
      renderScrollOffsetX, scrollOffsetY,
      scrollAreaX, scrollAreaY,
      scrollAreaX, scrollAreaY, scrollAreaW, scrollAreaH, cjkFallback
    );
  }

  // Report each painted value once: owned runs in paint order, then values
  // painted only as cross-pane overflow (their owning pane culled them).
  if (rc.textRuns && opts.onTextRun) {
    for (const run of rc.textRuns.owned.values()) opts.onTextRun(run);
    for (const [key, run] of rc.textRuns.foreign) {
      if (!rc.textRuns.owned.has(key)) opts.onTextRun(run);
    }
  }

  // ── Anchored DrawingML objects, in authored z-order ───────────
  const panes = drawingPanes({
    startRow, startCol, scrollOffsetX, scrollOffsetY,
    headerW: hw, headerH: hh, frozenW, frozenH, canvasW, canvasH,
    frozenStartRow: leadRows.first, frozenStartCol: leadCols.first,
  });
  setDrawingPassFaces(shapePaintingFaces());
  try {
    renderAnchoredDrawings(
      ctx, worksheet, colAxis, rowAxis, opts.loadedImages, cs, panes,
      worksheet.rightToLeft === true, canvasW, opts.threeD, opts.regionMap, opts.chartEx, cjkFallback, regionalFormat,
      page !== undefined,
    );
  } finally {
    setDrawingPassFaces(undefined);
  }

  // ── Anchored slicers (Office 2010+ pivot/table filter buttons) ──
  if (!chartSheet && worksheet.slicers && worksheet.slicers.length > 0) {
    for (const pane of panes) {
      renderSlicers(
        ctx, worksheet, colAxis, rowAxis, cs,
        pane.startRow, pane.startCol,
        pane.scrollOffsetX, pane.scrollOffsetY,
        pane.scrollAreaX, pane.scrollAreaY,
        pane.scrollAreaW, pane.scrollAreaH,
        worksheet.rightToLeft === true, canvasW, cjkFallback,
      );
    }
  }
}

/** Paint worksheet drawing objects in their DrawingML document order. */
function renderAnchoredDrawings(
  ctx: CanvasRenderingContext2D,
  ws: Worksheet,
  colAxis: SheetAxis,
  rowAxis: SheetAxis,
  loadedImages: Map<string, CanvasImageSource | null> | undefined,
  cs: number,
  panes: readonly DrawingPane[],
  rtl: boolean,
  canvasW: number,
  threeD?: ChartThreeDRenderer,
  regionMap?: ChartRegionMapRenderer,
  chartEx?: ChartExRenderer,
  cjkFallback?: CjkLang,
  regionalFormat?: string,
  printed = false,
): void {
  for (const drawing of drawingsInPaintOrder(ws)) {
    if (drawing.kind === 'image' && !loadedImages) continue;
    if (drawing.kind === 'shape') {
      renderShape(
        ctx, ws, colAxis, rowAxis, cs, panes,
        loadedImages, rtl, canvasW,
        drawing.anchor, drawing.shape, cjkFallback, printed,
      );
      continue;
    }
    for (const pane of panes) {
      const {
        startRow, startCol, scrollOffsetX, scrollOffsetY,
        scrollAreaX, scrollAreaY, scrollAreaW, scrollAreaH,
      } = pane;
      if (drawing.kind === 'image') {
        renderImages(
          ctx, ws, colAxis, rowAxis, loadedImages as Map<string, CanvasImageSource | null>, cs,
          startRow, startCol, scrollOffsetX, scrollOffsetY,
          scrollAreaX, scrollAreaY, scrollAreaW, scrollAreaH, rtl, canvasW,
          [drawing.anchor],
        );
      } else {
        renderCharts(
          ctx, ws, colAxis, rowAxis, cs,
          startRow, startCol, scrollOffsetX, scrollOffsetY,
          scrollAreaX, scrollAreaY, scrollAreaW, scrollAreaH, rtl, canvasW,
          loadedImages,
          [drawing.anchor],
          threeD,
          regionMap,
          chartEx,
          regionalFormat,
        );
      }
    }
  }
}
