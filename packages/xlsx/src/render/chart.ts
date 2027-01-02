/** Charts anchored to the worksheet. */
import {
  type ChartThreeDRenderer, type ChartRegionMapRenderer, type ChartExRenderer,
  chartImageFillStoreLookup, renderChart, PT_TO_PX, EMU_PER_PX,
} from '@silurus/ooxml-core';
import {
  chartFontSubstitutions, withChartFontSubstitutions,
} from '@silurus/ooxml-core/internal/chart-font-sources';
import type { Worksheet, ChartAnchor } from '../types.js';
import type { GridAxisGeometry } from '../internal/grid-axis-geometry.js';
import { fontSourcesByContext } from './cell-fonts.js';
import { sheetAnchoredRectX, sheetXForCol, sheetYForRow } from './sheet-position.js';

// ═══════════════════════════════════════════════════════════════════════════
// Chart rendering — delegated to @silurus/ooxml-core's unified renderer.
//
// The parser now emits the canonical `ChartModel` directly (see the Rust
// `From<ChartData> for ChartModel`), so there is no TS adapter here anymore —
// `anchor.chart` is passed straight to `renderChart`.
// ═══════════════════════════════════════════════════════════════════════════

// ── renderCharts ────────────────────────────────────────────────────────────

export function renderCharts(
  ctx: CanvasRenderingContext2D,
  ws: Worksheet,
  colAxis: GridAxisGeometry,
  rowAxis: GridAxisGeometry,
  cs: number,
  startRow: number,
  startCol: number,
  scrollOffsetX: number,
  scrollOffsetY: number,
  scrollAreaX: number,
  scrollAreaY: number,
  scrollAreaW: number,
  scrollAreaH: number,
  rtl: boolean,
  canvasW: number,
  loadedImages?: Map<string, CanvasImageSource | null>,
  anchors: readonly ChartAnchor[] = ws.charts,
  threeD?: ChartThreeDRenderer,
  regionMap?: ChartRegionMapRenderer,
  chartEx?: ChartExRenderer,
  regionalFormat?: string,
): void {
  if (scrollAreaW <= 0 || scrollAreaH <= 0) return;

  const scrollOriginSheetX = sheetXForCol(colAxis, startCol);
  const scrollOriginSheetY = sheetYForRow(rowAxis, startRow);
  const clipX = sheetAnchoredRectX(scrollAreaX, scrollAreaW, canvasW, rtl);

  for (const anchor of anchors) {
    const fromCol1 = anchor.fromCol + 1;
    const fromRow1 = anchor.fromRow + 1;
    const toCol1   = anchor.toCol   + 1;
    const toRow1   = anchor.toRow   + 1;

    const shX1 = sheetXForCol(colAxis, fromCol1) + (anchor.fromColOff * cs) / EMU_PER_PX;
    const shY1 = sheetYForRow(rowAxis, fromRow1) + (anchor.fromRowOff * cs) / EMU_PER_PX;
    const shX2 = sheetXForCol(colAxis, toCol1) + (anchor.toColOff * cs) / EMU_PER_PX;
    const shY2 = sheetYForRow(rowAxis, toRow1) + (anchor.toRowOff * cs) / EMU_PER_PX;

    const cw = shX2 - shX1;
    const ch = shY2 - shY1;
    if (cw <= 0 || ch <= 0) continue;

    const logicalCx = scrollAreaX + (shX1 - scrollOriginSheetX) - scrollOffsetX;
    const cx = sheetAnchoredRectX(logicalCx, cw, canvasW, rtl);
    const cy = scrollAreaY + (shY1 - scrollOriginSheetY) - scrollOffsetY;

    // A chart that begins or ends at the freeze line has no part in the pane
    // beyond it; painting it there would double its cost for nothing.
    if (cx + cw <= clipX || cx >= clipX + scrollAreaW) continue;
    if (cy + ch <= scrollAreaY || cy >= scrollAreaY + scrollAreaH) continue;

    ctx.save();
    ctx.beginPath();
    ctx.rect(clipX, scrollAreaY, scrollAreaW, scrollAreaH);
    ctx.clip();

    // Render the chart in its natural 96-DPI coordinate space, then let Canvas
    // scale the complete paint by the worksheet zoom. Passing a smaller rect
    // and only shrinking `ptToPx` leaves renderer-owned gaps/padding at fixed
    // screen pixels; that can repack or entirely suppress a manual legend at a
    // zoom step even though Excel scales the chart as one proportional object.
    ctx.save();
    if (cs !== 1) ctx.scale(cs, cs);
    // `anchor.chart` is already the canonical ChartModel emitted by the Rust
    // parser (`ooxml_common::chart::ChartModel`) — the former `adaptChartData`
    // default/mapping logic now lives in the parser's `From<ChartData>`.
    // Chart text paints the unscoped substitutions this realm's font sources
    // loaded (ChartModel.fontSubstitutions), as cell text does.
    renderChart(
      ctx,
      withChartFontSubstitutions(anchor.chart, chartFontSubstitutions(fontSourcesByContext.get(ctx))),
      cs === 1
        ? { x: cx, y: cy, w: cw, h: ch }
        : { x: cx / cs, y: cy / cs, w: cw / cs, h: ch / cs },
      PT_TO_PX,
      0,
      threeD,
      regionMap,
      loadedImages ? chartImageFillStoreLookup(loadedImages) : undefined,
      chartEx,
      regionalFormat,
      // Excel PDF controls at 75/100/200% view zoom and two scroll positions
      // retain the same page-grid tile matrix. Moving the chart 5 pt moves its
      // fill rectangle but leaves that matrix fixed. Keep the chart pattern on
      // the viewport grid (the existing main policy), while the CTM above
      // scales each cell with worksheet zoom on screen.
    );
    ctx.restore();
    ctx.restore();
  }
}
