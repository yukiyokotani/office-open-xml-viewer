// Entries of a classic legend: their text, line breaks and places. Apart from
// `legend.ts` because the optional 3-D module bundles it too.
import type { ChartModel } from '../../types/chart';
import { layoutOfficeLegend, layoutSizedLegend, OFFICE_LEGEND_KEY_EM, OFFICE_LEGEND_PT, OFFICE_LEGEND_SLOT_EM } from '../office-legend.js';
import type { OfficeLegendInput, OfficeLegendLayout } from '../office-legend.js';
import { authoredTextLines } from '../chart-text-lines.js';
import { breakDrawingMlText } from '../../drawingml-text/break.js';
import { elideToWidth } from '../text-elide.js';
import { textLineBox } from './fonts.js';
import { resolveManualLayoutRect, type ChartLegendReserve } from '../layout.js';

export interface LegendCells {
  cells: OfficeLegendLayout['cells'];
  /** From the left edge of the slot to its key, and the width of the key. */
  keyX: number;
  keyW: number;
  /** From the right edge of the key to the text. */
  gap: number;
}

export interface OfficeLegendKey { slotW: number; keyW: number; filledKeys: boolean }

export function filledLegendKey(lineHeights: readonly number[]): OfficeLegendKey {
  const lineH = Math.max(0, ...lineHeights);
  return { slotW: lineH * OFFICE_LEGEND_SLOT_EM, keyW: lineH * OFFICE_LEGEND_KEY_EM, filledKeys: true };
}

/** Office's line breaks of one legend entry (after spaces and hyphens, between
 *  East Asian characters, inside a word only when it fills a line). */
function wrapLegendEntry(ctx: CanvasRenderingContext2D, label: string, maxWidth: number): string[] {
  if (!(maxWidth > 0)) return [];
  const measureText = (text: string) => ctx.measureText(text).width;
  return authoredTextLines(label).flatMap(line => measureText(line) <= maxWidth
    ? [line]
    : breakDrawingMlText([{ type: 'text', text: line, style: null }], { maxWidth, measureText })
      .map(broken => broken.segments.map(part => part.type === 'text' ? part.text : ' ').join('').trimEnd()));
}

/** The text of one legend entry: CSS font, its size and the measured width. */
export interface LegendEntryText { label: string; font: string; fontPx: number; width: number }

export function legendLineHeights(ctx: CanvasRenderingContext2D, texts: readonly LegendEntryText[]): number[] {
  const lineBoxes = new Map<string, number>();
  return texts.map(({ font, fontPx }) => {
    let lineH = lineBoxes.get(font);
    if (lineH == null) lineBoxes.set(font, lineH = textLineBox(ctx, font).height * fontPx);
    return lineH;
  });
}

function legendTextInput(
  ctx: CanvasRenderingContext2D, chart: ChartModel, texts: readonly LegendEntryText[], ptToPx: number,
): Pick<OfficeLegendInput, 'side' | 'ptToPx' | 'breakLines'> {
  const pos = chart.legendPos ?? 'r';
  return {
    side: pos === 'l' || pos === 't' || pos === 'b' ? pos : 'r',
    ptToPx,
    breakLines(index, maxTextW) {
      const { label, font, width } = texts[index];
      if (width <= maxTextW) return { lines: authoredTextLines(label), width };
      ctx.font = font;
      const lines = wrapLegendEntry(ctx, label, maxTextW);
      return { lines, width: Math.max(0, ...lines.map(line => ctx.measureText(line).width)) };
    },
  };
}

/** Places of the key and the text in the slot of an entry. */
function legendSlotPlaces({ slotW, keyW }: OfficeLegendKey, ptToPx: number): Omit<LegendCells, 'cells'> {
  const keyX = (slotW - keyW) / 2 + OFFICE_LEGEND_PT.keyShift * ptToPx;
  return { keyX, keyW, gap: slotW + OFFICE_LEGEND_PT.textGap * ptToPx - keyX - keyW };
}

/** Paint laid-out entries from (`left`, `top`). `drawKey` gets the left edge and
 *  the middle of a key, paints it and sets the font and colour of its text. */
export function paintLegendCells(
  ctx: CanvasRenderingContext2D, legend: LegendCells,
  left: number, top: number, drawKey: (index: number, x: number, y: number) => void,
): void {
  for (const { index, x, y, lineH, textW, lines, cut } of legend.cells) {
    const keyLeft = left + x + legend.keyX;
    drawKey(index, keyLeft, top + y);
    ctx.textAlign = 'left';
    lines.forEach((line, at) => ctx.fillText(
      cut && at === lines.length - 1 ? elideToWidth(ctx, `${line}…`, textW) : line,
      keyLeft + legend.keyW + legend.gap, top + y + at * lineH,
    ));
  }
}

/** Lay out the legend of a classic chart as Office does. An authored size
 *  (`<c:legend><c:layout>`) places its entries, but `box` stays the automatic
 *  place, from which the authored one is resolved. */
export function layoutClassicLegend(
  ctx: CanvasRenderingContext2D, chart: ChartModel, texts: readonly LegendEntryText[], lineHeights: readonly number[],
  key: OfficeLegendKey, { w, h, titleH }: { w: number; h: number; titleH: number }, ptToPx: number,
): OfficeLegendLayout & LegendCells {
  const input: OfficeLegendInput = {
    ...legendTextInput(ctx, chart, texts, ptToPx), ...key, lineHeights,
    topRight: chart.legendPos === 'tr', w, h, titleH,
  };
  const layout = layoutOfficeLegend(input);
  const manual = chart.legendManualLayout;
  const { box } = layout;
  const sized = manual && (manual.w != null || manual.h != null)
    ? resolveManualLayoutRect(manual, { x: 0, y: 0, w, h }, box) : null;
  return {
    ...layout, ...legendSlotPlaces(key, ptToPx),
    ...(sized ? {
      cells: layoutSizedLegend(input, sized)
        .map(cell => ({ ...cell, x: box.x + cell.x, y: box.y + cell.y })),
    } : {}),
  };
}

/** Space that such a legend takes beside, above or below the plot. */
export function classicLegendReserve(chart: ChartModel, layout: OfficeLegendLayout, ptToPx: number): ChartLegendReserve {
  const { legendPos: pos } = chart;
  return {
    side: pos === 't' || pos === 'b' || pos === 'l' ? pos : 'r',
    reserveW: layout.reserveW,
    reserveH: layout.reserveH,
    // A legend moved by hand is not above the plot any more (unmeasured).
    ...(chart.legendManualLayout ? {} : { topH: layout.topH, bottomH: layout.bottomH }),
    plotMarginW: OFFICE_LEGEND_PT.plotMargin * ptToPx,
  };
}

/** Entries of a 3-D chart's legend whose size is authored. Its keys are filled,
 *  also those of lines, and it follows the rule of 2-D charts (30 pie, bar, line
 *  and area charts, Excel). */
export function layoutThreeDSizedLegend(
  ctx: CanvasRenderingContext2D, chart: ChartModel, texts: readonly LegendEntryText[],
  box: { w: number; h: number }, ptToPx: number,
): LegendCells {
  const lineHeights = legendLineHeights(ctx, texts);
  const key = filledLegendKey(lineHeights);
  return {
    ...legendSlotPlaces(key, ptToPx),
    cells: layoutSizedLegend({ ...legendTextInput(ctx, chart, texts, ptToPx), ...key, lineHeights }, box),
  };
}
