import type { ChartManualLayout } from '../types/chart';
import { resolveManualLayoutRect, type ManualLayoutRect } from './layout.js';

export interface TrendlineLabelPlacement {
  x: number;
  y: number;
  w: number;
  h: number;
  automatic: boolean;
}

/**
 * Resolve one measured trendline-label block.
 *
 * An automatic label ends `margins.right` before the end of its line and is
 * centred on it. It keeps `margins.y` from the top of the plot, but may leave the
 * plot sideways, up to about the edge of the chart: the same in Excel, Word and
 * PowerPoint (controls chart-2332-trendlabels, also for scatter charts and
 * reversed categories). The distance from the bottom of the plot is inferred, as
 * is the use for authored text and horizontal bars. Without an anchor the label
 * stands in the corner of the plot. A valid authored manual layout is resolved
 * against chart space and bypasses all of this.
 */
export function placeTrendlineLabel(
  chartRect: ManualLayoutRect,
  plotRect: ManualLayoutRect,
  measuredWidth: number,
  measuredHeight: number,
  fontPx: number,
  manual?: ChartManualLayout | null,
  automaticAnchor?: { x: number; y: number } | null,
  margins: { right: number; y: number } = { right: 0, y: 0 },
): TrendlineLabelPlacement | null {
  if (![measuredWidth, measuredHeight, fontPx].every(Number.isFinite) ||
      measuredWidth <= 0 || measuredHeight <= 0 || plotRect.w <= 0 || plotRect.h <= 0) return null;
  const inset = Math.max(4, fontPx * 0.5);
  const w = Math.min(measuredWidth, Math.max(0, plotRect.w - inset * 2));
  const h = Math.min(measuredHeight, plotRect.h);
  const between = (low: number, value: number, high: number): number => Math.max(low, Math.min(high, value));
  const wide = Math.min(measuredWidth, chartRect.w);
  const automatic = automaticAnchor ? {
    x: between(chartRect.x, automaticAnchor.x - margins.right - wide, chartRect.x + chartRect.w - wide),
    y: between(
      plotRect.y + margins.y, automaticAnchor.y - measuredHeight / 2, plotRect.y + plotRect.h - margins.y - measuredHeight,
    ),
    w: wide,
    h: measuredHeight,
  } : {
    x: Math.max(plotRect.x, plotRect.x + plotRect.w - inset - w),
    y: Math.min(plotRect.y + plotRect.h - h, plotRect.y + inset),
    w,
    h,
  };
  if (manual) {
    const resolved = resolveManualLayoutRect(manual, chartRect, automatic);
    if (resolved) return { ...resolved, automatic: false };
  }
  return { ...automatic, automatic: true };
}
