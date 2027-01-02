/** Tables: row heights, merged cells, cell fills, borders and text. */
import { clipCanvasHorizontally } from '@silurus/ooxml-core/internal/canvas-clip';
import type { TableElement, TableCell, Fill, Stroke, TextBody } from '../types';
import {
  crispOffset, EMU_PER_PT as PT_TO_EMU, hasTextWarp, fillDoubleBorder,
} from '@silurus/ooxml-core';
import { resolveTableBorderConflict } from '../table-border-conflict.js';
import {
  type RenderContext, type TextRunCallback, emuToPx, hexToRgba, applyFrameTransform,
} from './context.js';
import { shapeFillKey, paintPreparedShapeImageFill } from './image-fill.js';
import { resolveShapeFill, applyStroke } from './stroke.js';
import { type TableLayoutMemo, type TableCellText, dropTableLayouts } from './table-layout-memo.js';
import { renderTextBody } from './text-body.js';

/**
 * True for a table cell body that is effectively horizontal: `vert` omitted or
 * the ST_TextVerticalType token `horz`. DrawingML restricts the token as
 * xsd:token in both strict and transitional schemas, so whitespace collapse
 * admits only U+0020/TAB/LF/CR at its ends; NBSP or internal whitespace
 * cannot mean `horz`. Every other value (the vertical tokens vert, vert270,
 * eaVert, wordArtVert, wordArtVertRtl and mongolianVert, padded or not, and
 * unknown values) is not admitted.
 */
function isHorizontalCellVert(vert: unknown): boolean {
  return vert === undefined || typeof vert === 'string'
    && /^[ \t\r\n]*horz[ \t\r\n]*$/.test(vert);
}

/** A merged (rowSpan > 1) cell that row sizing resolves. */
interface TableMerge {
  ri: number;
  ci: number;
  /** Last row it spans. */
  last: number;
  earlierRule: boolean;
  /** Measured content height (px). */
  needed: number;
}

/**
 * The order in which row sizing resolves merged cells (given in reading
 * order). Every growth-rule merge comes first, by the row it ends on; the
 * earlier-rule merges follow in reading order, the order that rule always
 * used, each resolved against the rows as they then stand. The two rules
 * therefore cannot reorder each other: an earlier-rule merge (rotated,
 * stacked, warped, multi-column) changes neither the order nor the input of
 * any growth-rule merge, wherever it sits.
 *
 * Growth-rule merges resolve by the row they end on, not in reading order or
 * by span length. Synthetic PowerPoint controls (four rows, 24pt minima and
 * leading, zero margins) exported from PowerPoint for Mac, 2026-11-28/29:
 * - an eight-line merge over rows 1-3 beside a five-line merge over rows
 *   1-2, in either column order: 24/96/72/24 (reading order: 24/96/144/24);
 * - eight lines over rows 1-3 beside five over rows 3-4, in either column
 *   order: 24/24/144/24 (shortest span first: 24/24/144/96);
 * - five lines over rows 1-2 beside eight over rows 2-4: 24/96/24/72
 *   (longest first: 24/96/24/144).
 * Array.prototype.sort is stable: cells ending on the same row keep their
 * reading order. Exported for tests; built by appending one merge at a
 * time, so no argument list grows with the table.
 */
export function orderTableMerges<T extends Pick<TableMerge, 'last' | 'earlierRule'>>(
  merges: readonly T[],
): T[] {
  const order = merges.filter((merge) => !merge.earlierRule).sort((a, b) => a.last - b.last);
  for (const merge of merges) if (merge.earlierRule) order.push(merge);
  return order;
}

export function renderTable(
  ctx: CanvasRenderingContext2D,
  el: TableElement,
  scale: number,
  slideNumber?: number,
  rc: RenderContext = { themeMajorFont: null, themeMinorFont: null, dpr: 1 },
  onTextRun?: TextRunCallback,
): TablePaintedExtent {
  return renderTableWithLayoutMemo({ layouts: new Map(), payload: 0 }, ctx, el, scale, slideNumber, rc, onTextRun);
}

/** The grid a table paints (EMU): its grown row sum and its column sum,
 * from the frame's top-left corner, before the frame transform. */
export interface TablePaintedExtent {
  readonly height: number;
  readonly width: number;
}

/** renderTable with a caller-owned layout memo; exported for tests, which
 * observe its retention. Not re-exported from index.ts. Returns the painted
 * grid. */
export function renderTableWithLayoutMemo(
  memo: TableLayoutMemo,
  ctx: CanvasRenderingContext2D,
  el: TableElement,
  scale: number,
  slideNumber: number | undefined,
  rc: RenderContext = { themeMajorFont: null, themeMinorFont: null, dpr: 1 },
  onTextRun?: TextRunCallback,
): TablePaintedExtent {
  ctx.save();
  applyFrameTransform(ctx, el, scale);
  const x0 = emuToPx(el.x, scale);
  const y0 = emuToPx(el.y, scale);

  // ECMA-376 §21.1.2.1.1 describes spcFirstLastPara for a text body, but
  // PowerPoint does not apply its edge exception inside a:tc. PDF controls
  // with centred and top-anchored table cells retain identical glyph and row
  // positions for absent/0/1, with 12pt spcPts and 50% spcPct before or
  // after. A second paragraph does receive spcAft as an interior gap. Keep the
  // Office table-cell rule in both measurement and paint.
  //
  // PowerPoint also ignores bodyPr@numCol (ECMA-376 §21.1.2.1.1) inside
  // a:tc: a PowerPoint for Mac control (20pt Arial, zero insets, numCol="2"
  // spcCol="0") lays four short lines out in one column at the cell's left
  // edge, rows 24/96/24, both under a 24pt and under a 54pt a:tr@h that two
  // columns would fill, and wraps "mango lemon grape melon" in a 3in cell
  // at the full cell width (mango lemon grape / melon, rows 24/48/24),
  // identical to the same cell without numCol. pptx-021 slide 8 (W2,
  // numCol="2", "c1" a:br "c2", Windows and Mac) agrees: rows 24/48/24, both
  // lines in the first column. A cell of this package's PPTX parser input
  // (rc.tableCellTextColumns 'single', set at source admission) is
  // therefore measured and painted as one column at its full width. Every
  // other source (model sources such as legacyPpt or odp, a model passed to
  // the public renderSlide) keeps its columns: no control covers them.
  const producerFixedRows = el.rowHeightRule === 'fixedUnlessSlack'
    || rc.tableRowHeightRule === 'fixedUnlessSlack';
  const tableTextBody = (body: TextBody): TextBody => {
    const oneColumn = rc.tableCellTextColumns === 'single' && (body.numCol ?? 1) > 1;
    return body.spcFirstLastPara || oneColumn
      ? {
          ...body,
          ...(body.spcFirstLastPara ? { spcFirstLastPara: false } : {}),
          ...(oneColumn ? { numCol: 1 } : {}),
        }
      : body;
  };

  // Convert col widths to pixels.
  const colWidths = el.cols.map(c => emuToPx(c, scale));
  const numCols = colWidths.length;

  // Spanned width starting at column `ci` for `span` columns.
  const spannedWidth = (ci: number, span: number): number => {
    let w = 0;
    for (let c = ci; c < Math.min(ci + span, colWidths.length); c++) w += colWidths[c];
    return w;
  };

  // ── Row heights: content-driven growth ────────────────────────────────────
  // ECMA-376 §21.1.3.18 defines a:tr@h as the row height, and [MS-OE376]
  // §2.1.1347 constrains the authored value to zero or at least a minimum
  // derived from the cell margins. Neither makes the value a minimum: that
  // rows grow to fit their tallest cell's laid-out text, positive and zero
  // heights alike, is observed PowerPoint behaviour. Each cell's text body
  // is measured at its spanned width with the renderTextBody machinery
  // (measureOnly).
  const authoredRowHeights = el.rows.map(r => emuToPx(r.height, scale));
  const rowHeights = [...authoredRowHeights];
  // PowerPoint PDF controls (Windows and Mac) grow positive and zero rows in
  // tables whose graphic-frame extent equals the row sum, the case decks
  // from generators such as python-pptx write and rely on (#2345). The
  // frame extent takes no part: a PowerPoint for Mac control (2 columns x 3
  // rows, a:tr@h 24pt, zero margins, exact 24pt leading, 20pt text) exports
  // rows 24/72/24 for a middle row needing 72pt with frames of 72, 120 and
  // 48pt, and 24/24/24 without growth with frames of 120 and 48pt: each row
  // is max(a:tr@h, its content), slack is not spread over the rows and a
  // short frame shrinks none (2026-11-29). Each line of text, the last included,
  // takes its painted line box (measureNaturalLineSpacing). Browser fonts
  // that wrap differently from Office can change the grown height;
  // overflowing into the next row is the worse failure, because it breaks
  // the layout.
  //
  // A multi-column body (bodyPr@numCol > 1) of PPTX parser input grows its
  // row like any other: tableTextBody lays it out as one column at its full
  // width (see there), for sizing and paint alike.
  //
  // These cells keep the earlier rule, which grew a positive row only
  // when the frame extent exceeded the row sum, measured an omitted-lnSpc
  // line of a positive row by its glyph size, and spread a merged cell's
  // deficit evenly over its rows:
  // - a cell that is not effectively horizontal (isHorizontalCellVert, the
  //   same admission as the horizontal clip below). The supported rotated
  //   and stacked tokens (vert, eaVert, vert270, wordArtVert,
  //   wordArtVertRtl, mongolianVert) measure by their box width, which is
  //   not their laid-out extent; padded tokens and unknown values are
  //   laid out and measured as flat text, but the PowerPoint controls cover
  //   horizontal text only, so they keep the earlier rule too;
  // - every cell of a table whose row heights are fixed or minimum heights
  //   of its producer's model (`rowHeightRule: 'fixedUnlessSlack'` on the
  //   table, or `rc.tableRowHeightRule` for every table of a slide, set from
  //   the source option that claimed the input, so a provider need not mark
  //   its tables; the source rule wins over a table's own `contentGrows`). For OpenDocument presentations, row heights are
  //   style:row-height (fixed, OpenDocument 1.3 Part 3 §20.348) or
  //   style:min-row-height, and LibreOffice's growth of either is not
  //   measured here;
  // - a multi-column body that keeps its columns (any source but this
  //   package's PPTX parser, see tableTextBody): measureOnly stacks every
  //   line, while paint flows the lines into the columns, so the stacked
  //   sum is not the height the cell needs;
  // - a warped body (a:prstTxWarp other than textNoShape, ECMA-376
  //   §20.1.9.19, `hasTextWarp`): measureOnly lays it out as wrapped flat
  //   text, while paint (renderWarpedText) fits the unwrapped lines into the
  //   warp envelope, so the flat measure is not its extent either. No
  //   parser here produces one (PowerPoint ignores the warp of a cell), but
  //   a caller's own model can.
  const authoredRowsTotalEmu = el.rows.reduce((sum, row) => sum + row.height, 0);
  const frameHasSlack = el.height > authoredRowsTotalEmu;
  const keepsEarlierRule = (body: TextBody): boolean =>
    producerFixedRows
    || !isHorizontalCellVert(body.vert)
    || ((body.numCol ?? 1) > 1 && rc.tableCellTextColumns !== 'single')
    || (body.textWarp != null && hasTextWarp(body.textWarp.preset));

  // Row sizing records the layouts of growth-rule cells for the paint below
  // (tableParagraphLayout).
  const sizingInput = (earlierRule: boolean): TableCellText | undefined =>
    earlierRule ? undefined : { layouts: { memo, record: true }, paintedLineBox: true };
  // Shrink-to-fit cells are not sized by rows (they shrink instead), so they
  // keep their own paint geometry too.
  const paintInput = (body: TextBody): TableCellText => ({
    layouts: { memo, record: false },
    ...(keepsEarlierRule(body) || body.shrinkOnOverflow ? {} : { paintedLineBox: true }),
  });
  const sizingTextColor = (cell: TableCell, earlierRule: boolean): string | null =>
    !earlierRule && cell.textColor ? hexToRgba(cell.textColor) : null;
  // First pass: single-row (rowSpan ≤ 1) cells set their own row's minimum.
  for (let ri = 0; ri < el.rows.length; ri++) {
    const row = el.rows[ri];
    for (let ci = 0; ci < row.cells.length; ci++) {
      const cell = row.cells[ci];
      if (cell.hMerge || cell.vMerge) continue;
      if ((cell.rowSpan || 1) > 1) continue;
      if (!cell.textBody) continue;
      // Shrink-to-fit text (model sources, ODF §20.360) fits the cell as
      // authored: it shrinks instead of growing the row.
      if (cell.textBody.shrinkOnOverflow) continue;
      const earlierRule = keepsEarlierRule(cell.textBody);
      if (earlierRule && row.height > 0 && !frameHasSlack) continue;
      const cellW = spannedWidth(ci, cell.gridSpan || 1);
      // A growth-rule cell is measured with its own text colour, as painted,
      // so paint reuses these lines (tableParagraphLayout). An earlier-rule
      // cell keeps the earlier input, the black default: the colour takes
      // part in run coalescing and so in kerning and wrapping.
      const input = sizingInput(earlierRule);
      const needed = (renderTextBody(
        ctx, tableTextBody(cell.textBody), 0, 0, cellW, 0, scale,
        sizingTextColor(cell, earlierRule), 0, false, false,
        '#000000', slideNumber, rc, undefined, true, undefined, false,
        !earlierRule || row.height === 0, input,
      ) as number) || 0;
      if (needed > rowHeights[ri]) rowHeights[ri] = needed;
    }
  }

  // Second pass: rowSpan cells. When the merged content needs more than the
  // rows it spans, PowerPoint adds the whole deficit to the last spanned row:
  // PDF controls (Windows and Mac) with a 144 pt merged cell over minima of
  // 24+48, 24+24 and 48+24 pt (frame equal to the row sum) keep every earlier
  // row at its own height and grow only the last. Growth-rule merges are
  // resolved in the order of the row they end on, so a cell ending lower
  // sees the growth of every merge nested inside it whatever the column
  // order; earlier-rule merges follow (orderTableMerges).
  const spanCells: TableMerge[] = [];
  for (let ri = 0; ri < el.rows.length; ri++) {
    const row = el.rows[ri];
    for (let ci = 0; ci < row.cells.length; ci++) {
      const cell = row.cells[ci];
      if (cell.hMerge || cell.vMerge) continue;
      const span = cell.rowSpan || 1;
      if (span <= 1 || !cell.textBody) continue;
      if (cell.textBody.shrinkOnOverflow) continue;
      const last = Math.min(el.rows.length, ri + span) - 1;
      const earlierRule = keepsEarlierRule(cell.textBody);
      let hasAutoHeightRow = false;
      for (let r = ri; r <= last; r++) if (el.rows[r].height === 0) hasAutoHeightRow = true;
      // The earlier rule sizes a merge only over a zero-height row or under
      // frame slack.
      if (earlierRule && !hasAutoHeightRow && !frameHasSlack) continue;
      // The measured height does not depend on the row heights, so it is
      // taken once, here. A merge whose content already fits the rows after
      // the first pass never adds height (rows only grow) and is left out.
      const cellW = spannedWidth(ci, cell.gridSpan || 1);
      const input = sizingInput(earlierRule);
      const needed = (renderTextBody(
        ctx, tableTextBody(cell.textBody), 0, 0, cellW, 0, scale,
        sizingTextColor(cell, earlierRule), 0, false, false,
        '#000000', slideNumber, rc, undefined, true, undefined, false,
        !earlierRule || hasAutoHeightRow, input,
      ) as number) || 0;
      let firstPass = 0;
      for (let r = ri; r <= last; r++) firstPass += rowHeights[r];
      if (needed <= firstPass) continue;
      spanCells.push({ ri, ci, last, earlierRule, needed });
    }
  }
  for (const { ri, ci, last, earlierRule, needed } of orderTableMerges(spanCells)) {
    const cell = el.rows[ri].cells[ci];
    let have = 0;
    for (let r = ri; r <= last; r++) have += rowHeights[r];
    if (needed <= have) continue;
    if (earlierRule) {
      const extra = (needed - have) / (cell.rowSpan || 1);
      for (let r = ri; r <= last; r++) rowHeights[r] += extra;
    } else {
      rowHeights[last] += needed - have;
    }
  }

  // With the row rules of `producerFixedRows` the rows are stretched, in
  // proportion to their heights, to the height of the frame.
  const filled = emuToPx(el.height, scale) / rowHeights.reduce((sum, h) => sum + h, 0);
  if (producerFixedRows && filled > 1 && Number.isFinite(filled)) {
    for (let r = 0; r < rowHeights.length; r++) rowHeights[r] *= filled;
  }

  // The extent paint covers, in EMU: hit testing extends the authored frame
  // to it (TableHitExtents).
  const painted: TablePaintedExtent = {
    height: rowHeights.reduce((sum, h) => sum + h, 0) / scale,
    width: colWidths.reduce((sum, w) => sum + w, 0) / scale,
  };

  // ── Column x-positions ────────────────────────────────────────────────────
  // ECMA-376 §21.1.3.13 (a:tblPr@rtl): a right-to-left table places column 0
  // at the right edge, columns advancing leftward. We precompute the left
  // pixel edge of each column so RTL is a coordinate flip (no ctx.scale(-1,1)
  // which would mirror text and borders).
  const tableW = colWidths.reduce((a, b) => a + b, 0);
  const colLeft: number[] = new Array(numCols);
  if (el.rtl) {
    let right = x0 + tableW;
    for (let ci = 0; ci < numCols; ci++) {
      right -= colWidths[ci];
      colLeft[ci] = right;
    }
  } else {
    let left = x0;
    for (let ci = 0; ci < numCols; ci++) {
      colLeft[ci] = left;
      left += colWidths[ci];
    }
  }

  // Left pixel edge of a cell spanning columns [ci, ci+span). Under RTL the
  // span grows leftward, so the merged cell's left edge is the leftmost column.
  const spannedLeft = (ci: number, span: number): number =>
    el.rtl ? colLeft[ci + span - 1] : colLeft[ci];

  const rowTop: number[] = new Array(el.rows.length);
  {
    let y = y0;
    for (let ri = 0; ri < el.rows.length; ri++) { rowTop[ri] = y; y += rowHeights[ri]; }
  }

  // Text-run geometry is needed only by selection/find consumers. Ordinary
  // paint-only renders avoid frame trigonometry. A single callback reads the
  // current synchronous cell state, avoiding one closure allocation per cell.
  let tableTextRun: TextRunCallback | undefined;
  let cellHorzOverflow: 'clip' | 'overflow' | undefined;
  let textRunCell: Readonly<{ row: number; column: number }> = { row: 0, column: 0 };
  if (onTextRun) {
    // The canvas rotates/flips the complete graphic frame around the authored
    // table centre. The overlays group runs by their cell-sized text frame, so
    // move each cell centre through that same outer transform and carry the
    // rotation/flips to the DOM group. Applying the transform around the moved
    // cell centre is geometrically equivalent to applying it around the table
    // centre while preserving the local frame for vertical-text rotation.
    const frameW = emuToPx(el.width, scale);
    const frameH = emuToPx(el.height, scale);
    const frameCx = x0 + frameW / 2;
    const frameCy = y0 + frameH / 2;
    const rotationRad = (el.rotation * Math.PI) / 180;
    const rotationCos = Math.cos(rotationRad);
    const rotationSin = Math.sin(rotationRad);
    tableTextRun = (run) => {
      let dx = run.shapeX + run.shapeW / 2 - frameCx;
      let dy = run.shapeY + run.shapeH / 2 - frameCy;
      if (el.flipH) dx = -dx;
      if (el.flipV) dy = -dy;
      const cellCx = frameCx + rotationCos * dx - rotationSin * dy;
      const cellCy = frameCy + rotationSin * dx + rotationCos * dy;
      onTextRun({
        ...run,
        ...(el.id === undefined ? {} : { shapeId: el.id }),
        shapeX: cellCx - run.shapeW / 2,
        shapeY: cellCy - run.shapeH / 2,
        rotation: el.rotation,
        ...(el.flipH ? { shapeFlipH: true } : {}),
        ...(el.flipV ? { shapeFlipV: true } : {}),
        tableCell: textRunCell,
        ...(cellHorzOverflow === undefined ? {} : { cellHorzOverflow }),
      });
    };
  }

  // ECMA-376 border-collapse: paint every cell's fill + text body FIRST, then
  // every cell's borders, so a neighbouring cell's background fill can never
  // overpaint the half of a shared gridline an adjacent cell already drew.
  // (Mirrors the docx table renderer's two-pass order.) Collect each
  // non-continuation cell's paint box once; rowSpan/gridSpan and the RTL
  // coordinate flip are already baked into colX/rowY/cellW/cellH, so both passes
  // replay identical geometry.
  // Each job also records its GRID footprint (top-left slot ci/ri, its column
  // span and last row) so the border pass can find, for every interior gridline,
  // the neighbouring cell that shares it — DrawingML tables populate every grid
  // slot (a spanning `<a:tc>` is followed by `hMerge`/`vMerge` continuation
  // `<a:tc>`s), so `ci` is the true grid column index.
  const jobs: Array<{
    cell: TableCell; colX: number; rowY: number; cellW: number; cellH: number;
    ci: number; ri: number; span: number; lastRi: number;
  }> = [];
  // Grid-slot → job index occupancy, so an interior edge can look up the adjacent
  // cell. A spanning anchor fills every slot it covers; the neighbour query on any
  // covered slot resolves back to that anchor job.
  const occupancy: number[][] = el.rows.map(() => new Array<number>(numCols).fill(-1));
  for (let ri = 0; ri < el.rows.length; ri++) {
    const row = el.rows[ri];
    const rowY = rowTop[ri];
    for (let ci = 0; ci < row.cells.length; ci++) {
      const cell = row.cells[ci];
      // Merged-cell continuations are drawn by their anchor cell.
      if (cell.hMerge || cell.vMerge) continue;
      const span = cell.gridSpan || 1;
      const rspan = cell.rowSpan || 1;
      const cellW = spannedWidth(ci, span);
      let cellH = 0;
      for (let r = ri; r < Math.min(ri + rspan, rowHeights.length); r++) cellH += rowHeights[r];
      const colX = spannedLeft(ci, span);
      const lastRi = Math.min(ri + rspan - 1, el.rows.length - 1);
      const jobIndex = jobs.length;
      jobs.push({ cell, colX, rowY, cellW, cellH, ci, ri, span, lastRi });
      // Record this cell's grid footprint so interior-edge neighbour lookups
      // resolve to it (a spanning cell owns every slot it covers).
      for (let rj = ri; rj <= lastRi; rj++) {
        for (let cj = ci; cj < ci + span && cj < numCols; cj++) {
          occupancy[rj][cj] = jobIndex;
        }
      }
    }
  }

  // tblBg uses the full grown table rectangle, once, before alpha cell
  // fills. A per-cell background would restart theme gradients at every row.
  const tableHeight = rowHeights.reduce((sum, height) => sum + height, 0);
  // Keep the theme paint and band alpha intact. Solid/gradient matrix
  // controls agree with Office PDF vectors and Poppler rasterization; MuPDF
  // can differ by 1–2 RGB levels on non-white alpha composites. That PDF
  // rasterizer difference is not a colour compensation rule for Canvas.
  // Image fills share shape decoding, effects, crop/tile placement and cache
  // ownership; ordinary fills keep the canvas-aware gradient/pattern resolver.
  // Two antialiased fills that meet inside a device pixel let what is behind the
  // table through, a line along every column without a rule. So both end at the
  // same whole device pixel, unless the table is turned.
  const device = ctx.getTransform?.();
  const upright = device && device.b === 0 && device.c === 0 && device.a !== 0 && device.d !== 0;
  // The two cells of an edge reach it by different sums: the offset keeps a
  // half pixel on one side for both.
  const wholePixel = (at: number, step: number, origin: number) =>
    (Math.round(at * step + origin + 1e-4) - origin) / step;
  const paintTableFill = (fill: Fill | null, x: number, y: number, w: number, h: number, authoredWidth: number, authoredHeight: number) => {
    if (fill?.fillType === 'image') {
      ctx.beginPath();
      ctx.rect(x, y, w, h);
      paintPreparedShapeImageFill(ctx, fill, rc.shapeFillImages?.get(shapeFillKey(fill, authoredWidth, authoredHeight, el)),
        { x, y, w, h }, scale, false, el);
    } else {
      const paint = resolveShapeFill(fill, ctx, x, y, w, h, el.rotation, scale * PT_TO_EMU);
      if (paint) {
        ctx.fillStyle = paint;
        if (upright) {
          const [left, top] = [wholePixel(x, device.a, device.e), wholePixel(y, device.d, device.f)];
          ctx.fillRect(left, top,
            wholePixel(x + w, device.a, device.e) - left, wholePixel(y + h, device.d, device.f) - top);
        } else ctx.fillRect(x, y, w, h);
      }
    }
  };
  // Use the authored frame for both preparation and lookup, including rows
  // whose painted box grows with text. Prefix sums match merged-cell preload
  // arithmetic and keep this pass linear in the table grid.
  const authoredCols = [0], authoredRows = [0];
  for (const width of el.cols) authoredCols.push(authoredCols[authoredCols.length - 1] + width);
  for (const row of el.rows) authoredRows.push(authoredRows[authoredRows.length - 1] + row.height);
  const authoredTableWidth = authoredCols[authoredCols.length - 1];
  const authoredTableHeight = authoredRows[authoredRows.length - 1] || el.height;
  paintTableFill(el.background ?? null, x0, y0, tableW, tableHeight, authoredTableWidth, authoredTableHeight);

  // Pass 1: fills + text bodies.
  for (const { cell, colX, rowY, cellW, cellH, ci, ri } of jobs) {
    const authoredWidth = (authoredCols[Math.min(ci + (cell.gridSpan || 1), el.cols.length)] ?? 0) - (authoredCols[ci] ?? 0);
    const authoredHeight = (authoredRows[Math.min(ri + (cell.rowSpan || 1), el.rows.length)] - authoredRows[ri]) || el.height;
    paintTableFill(cell.fill, colX, rowY, cellW, cellH, authoredWidth, authoredHeight);
    // Text body — default run colour comes from the table style's tcTxStyle
    // (e.g. white header text on an accent fill); a run's explicit colour wins.
    // ECMA-376 Part 1 DrawingML CT_TableCell permits txBody to be absent. Empty
    // cells therefore emit no fabricated text run; the logical address on real
    // runs is enough for consumers to stop search matches at cell boundaries.
    if (cell.textBody) {
      if (tableTextRun) {
        textRunCell = { row: ri, column: ci };
      }
      const cellDefaultColor = cell.textColor ? hexToRgba(cell.textColor) : null;
      // ECMA-376 §21.1.3.17/§20.1.10.69 and the schema default: cells clip
      // horizontal overflow unless explicitly enabled. The interval belongs to
      // the physical merged-cell frame, inside the graphic-frame transform. Keep
      // the existing vertical overflow, row measurements and shape text policy.
      // Library policy: admit only an effective horizontal body (tcPr@vert,
      // already folded into body.vert, omitted or `horz`). How the physical x
      // interval maps onto rotated, stacked or unknown directions is not settled
      // here, so those bodies keep their previous unclipped paint and overlays.
      // isHorizontalCellVert gives the xsd:token admission. Apply it only to
      // admission, leaving the body/paint policy intact. Keep this tolerant for caller-supplied and previously parsed models too;
      // normalizing the shared direction would also change orientation dispatch.
      const isHorizontal = isHorizontalCellVert(cell.textBody.vert);
      cellHorzOverflow = !isHorizontal ? undefined
        : cell.horzOverflow === 'overflow' ? 'overflow' : 'clip';
      ctx.save();
      try {
        if (cellHorzOverflow === 'clip') clipCanvasHorizontally(ctx, colX, cellW);
        renderTextBody(
          ctx,
          tableTextBody(cell.textBody),
          colX,
          rowY,
          cellW,
          cellH,
          scale,
          cellDefaultColor,
          0,
          false,
          false,
          '#000000',
          slideNumber,
          rc,
          tableTextRun,
          false,
          undefined,
          false,
          false,
          paintInput(cell.textBody),
        );
      } finally {
        // The cell is painted: its measured layouts are not needed again.
        dropTableLayouts(memo, cell.textBody.paragraphs);
        ctx.restore();
      }
    }
  }

  // Pass 2: borders, painted on top of every fill.
  //
  // SPEC IS SILENT on adjacent-cell border conflict for DrawingML/PresentationML
  // tables (unlike WordprocessingML §17.4.66). When cell spacing is zero, two
  // neighbouring cells each contribute a line for the SHARED interior gridline;
  // the OLD code drew both, so the later-painted cell won by paint order (and a
  // translucent line doubled its ink). We now draw each gridline EXACTLY ONCE via
  // a single-ownership convention (the pptx leg / structural mirror of docx
  // PR #811, §17.4.66):
  //   • outer table edges → the single bordering cell draws its own line;
  //   • interior VERTICAL line → the physically-LEFT cell owns it (drawn as its
  //     physical-right edge), resolved against the physically-right neighbour;
  //   • interior HORIZONTAL line → the physically-ABOVE cell owns it (drawn as its
  //     bottom edge), resolved against the below neighbour.
  // The winner between two conflicting facing lines is chosen by our DEFINED,
  // deterministic rule (spec silent): null loses → wider wins → darker wins →
  // owner (reading-order-first) wins. See `resolveTableBorderConflict`.
  //
  // Crispness nudge (see crispOffset): an axis-aligned thin grid line whose
  // device-pixel width is odd straddles two device rows/cols on a DPR=1 display
  // (each ~50% ink → blurry). Snapping the cell edge perpendicular to the line
  // onto the nearest crisp device position centers an odd-width stroke on one
  // device row/col → crisp. `applyStroke` sets ctx.lineWidth to the logical
  // width, so we read it back to pick the right offset, and the snap delta is
  // derived from the edge's own coordinate (fractional-safe). Horizontal edges
  // (T/B) shift Y from their y; vertical edges (L/R) shift X from their x.
  // Diagonals can't be pixel-aligned, so untouched.
  const dpr = rc.lineDpr ?? rc.dpr;

  // Resolve the job whose grid footprint covers slot (ri, ci), or null when the
  // slot is empty / out of range (an occupancy value of -1 or an index off-grid).
  const jobAt = (ri: number, ci: number): typeof jobs[number] | null => {
    if (ri < 0 || ri >= occupancy.length) return null;
    if (ci < 0 || ci >= numCols) return null;
    const idx = occupancy[ri][ci];
    return idx < 0 ? null : jobs[idx];
  };

  const strokeSeg = (
    stroke: Stroke,
    x1: number, y1: number, x2: number, y2: number,
  ) => {
    applyStroke(ctx, stroke, scale, {
      x: Math.min(x1, x2),
      y: Math.min(y1, y2),
      w: Math.max(1, Math.abs(x2 - x1)),
      h: Math.max(1, Math.abs(y2 - y1)),
    }, el.rotation);
    // ECMA-376 §20.1.8.42 `cmpd="dbl"`: table borders use the same
    // device-pixel-safe rail/gap/rail painter as the other OOXML renderers.
    // A fill-based painter is important for thin rules because two independently
    // snapped canvas strokes can collapse onto one device row. Preserve dashed
    // compound lines on the existing stroke path until their rail-wise dash
    // phase can be represented without changing authored semantics.
    if (
      stroke.cmpd === 'dbl'
      && !stroke.dashStyle
      && !(stroke.customDash?.length)
      && (x1 === x2 || y1 === y2)
    ) {
      ctx.fillStyle = ctx.strokeStyle;
      fillDoubleBorder(
        ctx,
        x1,
        y1,
        x2,
        y2,
        Math.max(0.5, emuToPx(stroke.width, scale)),
        dpr,
      );
      return;
    }
    // Vertical edge (x1===x2) nudges X; horizontal edge (y1===y2) nudges Y.
    const dx = x1 === x2 ? crispOffset(x1, ctx.lineWidth, dpr) : 0;
    const dy = y1 === y2 ? crispOffset(y1, ctx.lineWidth, dpr) : 0;
    ctx.beginPath();
    ctx.moveTo(x1 + dx, y1 + dy);
    ctx.lineTo(x2 + dx, y2 + dy);
    ctx.stroke();
  };

  for (const j of jobs) {
    const { cell, colX, rowY, cellW, cellH } = j;
    ctx.save();

    // Map this cell's LOGICAL border specs onto PHYSICAL sides. Under a
    // right-to-left table (§21.1.3.13) logical column 0 is at the physical RIGHT,
    // so a cell's logical-left border (`borderL`) paints on its physical-right
    // edge and its logical-right border (`borderR`) on its physical-left edge;
    // the physically-right NEIGHBOUR sits at a LOWER logical column. LTR keeps the
    // natural mapping.
    const physLeftSpec = el.rtl ? cell.borderR : cell.borderL;
    const physRightSpec = el.rtl ? cell.borderL : cell.borderR;
    const physLeftOuter = el.rtl ? j.ci + j.span === numCols : j.ci === 0;
    const physRightOuter = el.rtl ? j.ci === 0 : j.ci + j.span === numCols;
    // Grid slot of the physically-right neighbour (whose facing edge conflicts
    // with THIS cell's physical-right line). LTR: the column just past this span.
    // RTL: the column just before this cell's leading logical column.
    const physRightNbrCi = el.rtl ? j.ci - 1 : j.ci + j.span;
    // The neighbour's facing edge is the one on ITS physical-left side, i.e. its
    // logical-right spec under RTL, logical-left spec otherwise.
    const nbrPhysLeftSpec = (nb: TableCell): Stroke | null => (el.rtl ? nb.borderR : nb.borderL);

    // TOP: only the outer top row draws its own top; interior tops are owned by
    // the cell above (its bottom). Vertical direction is unaffected by RTL.
    if (j.ri === 0 && cell.borderT) {
      strokeSeg(cell.borderT, colX, rowY, colX + cellW, rowY);
    }
    // PHYSICAL LEFT: only the outer-left column draws its own left; interior
    // lefts are owned by the physically-left neighbour (its right edge).
    if (physLeftOuter && physLeftSpec) {
      strokeSeg(physLeftSpec, colX, rowY, colX, rowY + cellH);
    }
    // BOTTOM: outer bottom → own spec; interior → resolve THIS cell's bottom
    // against the below neighbour's top and draw the single winner.
    {
      if (j.lastRi === el.rows.length - 1) {
        const spec = cell.borderB;
        if (spec) strokeSeg(spec, colX, rowY + cellH, colX + cellW, rowY + cellH);
      } else {
        // #824 — the shared horizontal edge below this cell may face SEVERAL finer
        // below-cells with differing borderT (this cell is wider via gridSpan).
        // Subdivide the edge at those cells' column boundaries and resolve EACH
        // sub-segment against its OWN below neighbour, drawing a per-segment winner
        // rather than resolving the whole span against the origin slot alone.
        const belowRi = j.lastRi + 1;
        const y = rowY + cellH;
        const cEndMax = Math.min(j.ci + j.span, numCols);
        let cj = j.ci;
        while (cj < cEndMax) {
          const idx = occupancy[belowRi][cj];
          let cEnd = cj + 1;
          while (cEnd < cEndMax && occupancy[belowRi][cEnd] === idx) cEnd++;
          const below = jobAt(belowRi, cj);
          const spec = resolveTableBorderConflict(cell.borderB, below ? below.cell.borderT : null);
          if (spec) {
            const segLeft = spannedLeft(cj, cEnd - cj);
            const segW = spannedWidth(cj, cEnd - cj);
            strokeSeg(spec, segLeft, y, segLeft + segW, y);
          }
          cj = cEnd;
        }
      }
    }
    // PHYSICAL RIGHT: outer-right → own spec; interior → resolve THIS cell's
    // physical-right line against the physically-right neighbour's facing edge
    // (so each shared vertical line is drawn once).
    {
      if (physRightOuter) {
        const spec = physRightSpec;
        if (spec) strokeSeg(spec, colX + cellW, rowY, colX + cellW, rowY + cellH);
      } else {
        // #824 — a rowSpan cell's physical-right edge may face SEVERAL finer
        // right-neighbours down the rows it spans, with differing facing specs.
        // Subdivide the edge at those neighbours' row boundaries and resolve EACH
        // sub-segment against its OWN neighbour's facing (physical-left) edge.
        const x = colX + cellW;
        let rj = j.ri;
        while (rj <= j.lastRi) {
          const idx = occupancy[rj][physRightNbrCi];
          let rEnd = rj;
          while (rEnd + 1 <= j.lastRi && occupancy[rEnd + 1][physRightNbrCi] === idx) rEnd++;
          const right = jobAt(rj, physRightNbrCi);
          const spec = resolveTableBorderConflict(physRightSpec, right ? nbrPhysLeftSpec(right.cell) : null);
          if (spec) strokeSeg(spec, x, rowTop[rj], x, rowTop[rEnd] + rowHeights[rEnd]);
          rj = rEnd + 1;
        }
      }
    }

    // Diagonal borders: top-left→bottom-right and bottom-left→top-right. These
    // are never shared between cells, so they are always drawn per-cell (and are
    // not pixel-aligned).
    if (cell.diagonalTl) {
      applyStroke(ctx, cell.diagonalTl, scale, {
        x: colX, y: rowY, w: cellW, h: cellH,
      }, el.rotation);
      ctx.beginPath();
      ctx.moveTo(colX, rowY);
      ctx.lineTo(colX + cellW, rowY + cellH);
      ctx.stroke();
    }
    if (cell.diagonalTr) {
      applyStroke(ctx, cell.diagonalTr, scale, {
        x: colX, y: rowY, w: cellW, h: cellH,
      }, el.rotation);
      ctx.beginPath();
      ctx.moveTo(colX + cellW, rowY);
      ctx.lineTo(colX, rowY + cellH);
      ctx.stroke();
    }
    ctx.restore();
  }
  ctx.restore();
  return painted;
}
