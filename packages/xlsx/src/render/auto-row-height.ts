/** Heights of rows that author none: derived from their cells and kept beside the model. */
import { type CjkLang, resolveRegionalFormat } from '@silurus/ooxml-core';
import type { Worksheet, Styles, Cell, CellFont, CellXf, MergeCell } from '../types.js';
import {
  formatCellValueWithColor, indexStyleNumFmts, type FormattedCell, type StyleNumFmtIndex,
} from '../number-format.js';
import { beginCfPass, evaluateCf, textRules } from '../conditional-format.js';
import { GridGeometry } from '../internal/grid-geometry.js';
import { rowResizeRanges, rowResizeContains } from '../internal/worksheet-size-context.js';
import { rowHeightToPx, pxToRowHeight } from '../internal/grid-metrics.js';
import {
  DEFAULT_FONT_SIZE, getGridGeometryForWorksheet, buildFont, cellIndentPx, cellInsets, cellLinePx, printsText,
} from './cell-fonts.js';
import {
  richLinePx, vMetricPx, cellSymbolPaint, symbolRichRuns, richRunSegments, paintedSlots, plainSlots,
  applyRunFont, cellBreaksLines, unwrappedLineText, paintedCellRuns, wrapTextLines,
  layoutRichTextLines, generalHorizontalAlignment, breaksAtLineFeedsOnly,
} from './cell-text.js';
import {
  stackedAutoHeightPx, stackedBreaks, stackedIndentPx, stackedSlots,
} from './stacked-text.js';
import { layeredCellFont } from './table-style.js';
import { resolveXf } from './cell-xf.js';
import { getSheetRenderCache } from './sheet-render-cache.js';

/** Worksheets whose absent row heights have already been resolved against the
 * loaded document fonts and effective column widths. Kept outside the public
 * model: parsed `row.height` / `rowHeights` continue to mean authored OOXML,
 * while viewer-owned projections may carry the derived display heights. */
interface AutoRowHeightState {
  /** Derived point heights keyed by 1-based row. Used to distinguish an
   * automatic value from a later user resize when column widths change. */
  derived: Map<number, number>;
}

const autoRowHeightState = new WeakMap<Worksheet, AutoRowHeightState>();

function requiredAutoCellHeightPx(
  ctx: CanvasRenderingContext2D,
  cell: Cell,
  formatted: FormattedCell,
  font: CellFont,
  xf: CellXf,
  cellWidthPx: number,
  indentPx: number,
  breaksLines: boolean,
  cjkFallback?: CjkLang,
): number {
  const paddingX = 3;
  const paddingY = 2;
  const alignH = xf.alignH ?? generalHorizontalAlignment(cell.value.type);
  const rotation = xf.textRotation ?? 0;
  const keepsLineFeeds = breaksLines || rotation === 255;
  const rawRuns = paintedCellRuns(cell, keepsLineFeeds);
  // Measured exactly as paint measures: the painted form and font of the
  // value and of each rich run (symbol-paint.ts), on one line unless the
  // value breaks lines (cellBreaksLines) or is stacked.
  const text = keepsLineFeeds ? formatted.text : unwrappedLineText(formatted.text);
  const painted = cellSymbolPaint(ctx, font, text, 1, cjkFallback);
  const symbolRuns = symbolRichRuns(ctx, rawRuns, font, 1, cjkFallback, painted);
  const runs = symbolRuns ?? rawRuns;

  ctx.font = buildFont(ctx, painted.font, 1, cjkFallback, painted.text);
  // The wrapping width of paint. An icon-set icon narrows only a number's
  // text area, and a number is one line (below).
  const indent = cellInsets(ctx, xf, alignH, indentPx, formatted);
  const availableWidth = Math.max(1, cellWidthPx - indent.left - indent.right - paddingX * 2);
  if (rotation === 255) {
    const slots = stackedSlots(ctx, runs?.length ? paintedSlots(runs, font) : plainSlots(text, painted, font.color));
    return stackedAutoHeightPx(slots, stackedBreaks(cell, xf), cellWidthPx, paddingY) + stackedIndentPx(xf, indentPx);
  }
  if (rotation > 0) {
    const angle = rotation <= 90
      ? rotation * Math.PI / 180
      : (rotation - 90) * Math.PI / 180;
    // A value painted as runs is one line of its runs (the rotated rich
    // paint), as tall as its largest run.
    const segments = symbolRuns && richRunSegments(ctx, symbolRuns, font, 1, cjkFallback);
    const lineHeight = segments
      ? Math.max(...segments.map((seg) => cellLinePx(ctx, seg.font, 1)))
      : cellLinePx(ctx, font, 1);
    const textWidth = segments
      ? segments.reduce((sum, seg) => sum + seg.width, 0)
      : ctx.measureText(painted.text.replace(/\n/g, ' ')).width;
    return Math.abs(Math.sin(angle)) * textWidth
      + Math.abs(Math.cos(angle)) * lineHeight
      + paddingY * 2;
  }

  let lineHeights: number[];
  // The lines paint lays out. A wrapped number has those of its format's
  // line feeds and no other. (Excel keeps the row of such a number one line
  // high and shows one of the two lines; which one is not yet measured, so
  // the row is fitted to both, issue #2592.)
  const maxWidth = breaksAtLineFeedsOnly(cell, xf) ? Infinity : availableWidth;
  if (!breaksLines) {
    // One line, as tall as the largest font. The cell's own counts also where
    // every run is smaller (PDF of Windows Excel).
    lineHeights = [largestLinePx(ctx, cell, font)];
  } else if (runs?.length) {
    lineHeights = layoutRichTextLines(ctx, runs, font, 1, maxWidth, cjkFallback)
      .map((line) => richLinePx(ctx, line, font, 1));
  } else {
    ctx.font = buildFont(ctx, painted.font, 1, cjkFallback, painted.text);
    const lineHeight = cellLinePx(ctx, font, 1);
    lineHeights = wrapTextLines(ctx, painted.text, maxWidth).map(() => lineHeight);
  }

  const textHeight = lineHeights.reduce((sum, height) => sum + height, 0);
  // One ordinary 11pt line fits Excel's 15pt default row: its design line box
  // plus the bottom inset is exactly 20 CSS px. Multi-line blocks need both
  // top and bottom insets because they use the wrapped top-baseline painter.
  return textHeight + (lineHeights.length > 1 ? paddingY * 2 : paddingY);
}

/** Height in px of a line of the largest font in a cell, in print of the highest. */
function largestLinePx(ctx: CanvasRenderingContext2D, cell: Cell, font: CellFont): number {
  if (!printsText(ctx)) return vMetricPx(largestFontSize(cell, font), 1, 1.2);
  let line = cellLinePx(ctx, font, 1);
  if (cell.value.type === 'text') {
    for (const run of cell.value.runs ?? []) line = Math.max(line, cellLinePx(ctx, applyRunFont(font, run), 1));
  }
  return line;
}

/** The font of cells without a style of their own: no name stands for it. */
export function normalCellFont(worksheet: Worksheet): CellFont {
  return {
    name: null, size: worksheet.normalFontSize ?? worksheet.defaultFontSize ?? DEFAULT_FONT_SIZE,
    bold: worksheet.defaultFontBold === true, italic: worksheet.defaultFontItalic === true,
    underline: false, strike: false, color: null,
  };
}

/** The largest font size in a cell, its own or that of a run, in points. (Not
 *  `Math.max(...sizes)`: a value can have more runs than a call takes
 *  arguments.) */
function largestFontSize(cell: Cell, font: CellFont): number {
  let sizePt = font.size;
  if (cell.value.type === 'text') {
    for (const run of cell.value.runs ?? []) sizePt = Math.max(sizePt, applyRunFont(font, run).size);
  }
  return sizePt;
}

function cellCanGrowAutomaticRow(
  ctx: CanvasRenderingContext2D,
  cell: Cell,
  font: CellFont,
  xf: CellXf,
  defaultFontLineHeightPx: number,
): boolean {
  if (cellBreaksLines(cell, xf) || (xf.textRotation ?? 0) > 0) return true;
  // Excel's authored/default row height already accommodates a Normal-style
  // single line. Comparing that design line box with the rounded CSS-pixel row
  // height can spuriously grow every ordinary row by one pixel (for example a
  // 14.25pt default row rounds to 19px while Calibri 11pt plus cell inset is
  // 20px). Only a font whose design line box exceeds the workbook Normal font
  // can make an otherwise unwrapped, single-line cell eligible for auto-fit.
  return largestLinePx(ctx, cell, font) > defaultFontLineHeightPx;
}

/**
 * Resolve Excel's display-time row auto-fit for rows that omit `row@ht`.
 *
 * ECMA-376 Part 1 §18.3.1.73 defines `customHeight` only as the fact that a row
 * was manually sized and defines `ht` as the point height; it does not specify
 * an auto-fit formula. Office behavior therefore supplies the limited
 * compatibility contract here: explicit/hidden heights win, and unmerged cells use
 * the exact same Canvas wrapping, rich-run line metrics, font fallback, and
 * rotation geometry as cell paint. Only text that breaks lines
 * (cellBreaksLines) has more than one: a number is one line. A cell without a
 * value counts with its font.
 *
 * Each cell of a merge within one row, covered or not, counts one horizontal
 * line of its largest font, its own or that of a run, whatever its wrapping or
 * rotation; the cells of a merge over several rows do not count. Controls in
 * PDFs of Windows Excel: text of 14 to 28 pt, empty cells, numbers, larger and
 * smaller runs, wrapped, rotated and stacked text, and merges over two rows. The
 * heights stored in public workbooks that Excel saved, nearly all of them .xls,
 * agree: in rows not marked as sized by hand whose largest font is in a merge, by
 * 1.5pt or more and without rotated, rich or other wrapped text, that font set
 * the height in 2943 of 2948 rows for a merge within the row, and in 4 of 1070
 * for a merge over rows.
 *
 * A manually set default (`sheetFormatPr@customHeight`) is the height of the
 * rows without a `<row>` element only. Excel fits the others to their cells, one
 * line of the Normal font at least, be the default lower or higher (PDFs of
 * Windows Excel with defaults of 12 and 24 pt, and of the chart specimens
 * xlsx-009 and xlsx-016 on both systems).
 *
 * In print (bindPrintFonts) a line is as high as the face that is drawn says.
 * The function mutates only a viewer/render-owned worksheet projection.
 * Standalone calls default to the calling realm’s regional format.
 */
export function applyAutoRowHeights(
  ctx: CanvasRenderingContext2D,
  worksheet: Worksheet,
  styles: Styles,
  cjkFallback?: CjkLang,
  regionalFormat = resolveRegionalFormat(),
): boolean {
  if (autoRowHeightState.has(worksheet) || worksheet.isChartSheet) return false;
  // One numFmt index, built at the first formatted cell, for the rest of
  // this pass (`styles` is library-owned parsed data; see indexStyleNumFmts).
  let numFmtIndex: StyleNumFmtIndex | undefined;

  const geometry = getGridGeometryForWorksheet(worksheet);
  const defaultHeightPx = rowHeightToPx(worksheet.defaultRowHeight);
  // Row auto-fit compares against the Normal style's font; column MDW uses
  // the default font (`<fonts>[0]`), which may differ.
  const defaultFontLineHeightPx = cellLinePx(ctx, normalCellFont(worksheet), 1);
  // A default that is not manual is kept unless it is lower than the text.
  const leastHeightPx = worksheet.defaultRowHeightCustom === true || defaultHeightPx < defaultFontLineHeightPx
    ? defaultFontLineHeightPx + 2 : defaultHeightPx;
  const { cfContext, mergeAnchorSet, mergeSkipSet, structuredStyleMap } =
    getSheetRenderCache(worksheet, styles);
  const mergesWithinRow = new Map<number, MergeCell[]>();
  for (const merge of worksheet.mergeCells ?? []) {
    if (merge.top !== merge.bottom) continue;
    const merges = mergesWithinRow.get(merge.top);
    if (merges) merges.push(merge); else mergesWithinRow.set(merge.top, [merge]);
  }
  beginCfPass(cfContext);
  const heightRules = textRules(cfContext, styles.dxfs ?? []);
  const derived = new Map<number, number>();
  let changed = false;
  ctx.save();
  try {
    for (const row of worksheet.rows) {
      // `height !== null` is the parser-preserved `row@ht` fact. A pre-existing
      // view override on an otherwise automatic row (resize/worker projection)
      // is also authoritative for this projection.
      if (
        row.hidden ||
        row.customHeight === true ||
        row.height !== null ||
        rowResizeContains(rowResizeRanges(worksheet), row.index) ||
        Object.hasOwn(worksheet.rowHeights, row.index)
      ) continue;
      let requiredPx = leastHeightPx;
      for (const cell of row.cells) {
        const key = `${row.index}:${cell.col}`;
        const merged = mergeAnchorSet.has(key) || mergeSkipSet.has(key);
        const { font, xf } = resolveXf(styles, cell.styleIndex ?? 0);
        if (merged || cell.value.type === 'empty') {
          const lineHeightPx = largestLinePx(ctx, cell, font);
          if (lineHeightPx <= defaultFontLineHeightPx || lineHeightPx + 2 <= requiredPx) continue;
          if (merged && !mergesWithinRow.get(row.index)?.some(
            ({ left, right }) => left <= cell.col && cell.col <= right,
          )) continue;
          requiredPx = lineHeightPx + 2;
          continue;
        }
        // The common spreadsheet case (ordinary unwrapped default-font cells)
        // cannot exceed the default row. Avoid number formatting, CF lookup,
        // and Canvas measurement for those cells so one-time auto-fit remains
        // O(cells) with a small constant even on a dense virtualized sheet.
        if (!cellCanGrowAutomaticRow(ctx, cell, font, xf, defaultFontLineHeightPx)) continue;
        const cf = evaluateCf(cell, row.index, cell.col, cfContext, styles.dxfs ?? [], heightRules);
        const measuredFont = layeredCellFont(font, cf, structuredStyleMap.get(key));
        const formatted = formatCellValueWithColor(cell, styles, cf.numFmt, worksheet.date1904, numFmtIndex ??= indexStyleNumFmts(styles.numFmts), regionalFormat);
        const text = formatted.text;
        if (!text || (text === '0' && worksheet.showZeros === false)) continue;
        const cellWidthPx = geometry.col.sizeOf(cell.col);
        requiredPx = Math.max(requiredPx, requiredAutoCellHeightPx(
          ctx, cell, formatted, measuredFont, xf, cellWidthPx, cellIndentPx(ctx, worksheet, xf, 1),
          cellBreaksLines(cell, xf), cjkFallback,
        ));
      }
      // In print the lines are not whole pixels. The height of the Normal font is
      // rounded there to what Excel gives a row.
      const roundedPx = printsText(ctx) ? Math.round(requiredPx) : Math.ceil(requiredPx);
      if (roundedPx !== defaultHeightPx) {
        const pointHeight = pxToRowHeight(roundedPx);
        worksheet.rowHeights[row.index] = pointHeight;
        derived.set(row.index, pointHeight);
        changed = true;
      }
    }
  } finally {
    ctx.restore();
  }
  autoRowHeightState.set(worksheet, { derived });
  if (changed) GridGeometry.invalidate(worksheet);
  return changed;
}

export function hasPreparedAutoRowHeights(worksheet: Worksheet): boolean {
  return autoRowHeightState.has(worksheet);
}

/** @internal Viewer/worker transport of display-derived heights. The returned
 * map is immutable by convention; authored/manual row sizes are deliberately
 * absent so they remain a separate override class. */
export function derivedAutoRowHeights(worksheet: Worksheet): ReadonlyMap<number, number> {
  return autoRowHeightState.get(worksheet)?.derived ?? new Map();
}

/** @internal Mark a render-local worker projection whose derived row heights
 * were already supplied by its owning viewer. */
export function markAutoRowHeightsPrepared(worksheet: Worksheet): void {
  if (!autoRowHeightState.has(worksheet)) {
    autoRowHeightState.set(worksheet, { derived: new Map() });
  }
}

/** Drop display-derived row heights before refitting after a view-only column
 * resize. A row manually resized after auto-fit is intentionally preserved:
 * its current value no longer equals the derived value recorded here. */
export function invalidateAutoRowHeights(
  worksheet: Worksheet,
  preserveRows: Iterable<number> = [],
): void {
  const state = autoRowHeightState.get(worksheet);
  if (!state) return;
  const preserved = new Set(preserveRows);
  let changed = false;
  for (const [row, derived] of state.derived) {
    if (rowResizeContains(rowResizeRanges(worksheet), row)) continue;
    if (preserved.has(row)) continue;
    if (worksheet.rowHeights[row] !== derived) continue;
    delete worksheet.rowHeights[row];
    changed = true;
  }
  autoRowHeightState.delete(worksheet);
  if (changed) GridGeometry.invalidate(worksheet);
}
