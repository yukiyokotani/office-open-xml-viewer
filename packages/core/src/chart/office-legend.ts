// Geometry of the automatic legend of classic 2-D charts.
//
// ECMA-376 defines none (§21.2.2.93 legend, §21.2.2.88 layout: without
// `<c:manualLayout>` the placement is application-defined). The values were
// measured in PDFs of Word, PowerPoint and Excel for Windows, which agree
// within 0.4 pt: 170 charts 150 to 720 pt wide and 108 to 432 pt high, 7 to
// 20 pt text, Arial, Times New Roman, Calibri and Aptos, pie, column, line and
// stock charts. `L` is the line height of the legend text, the ascent and
// descent of its font.
//
// Keys: the text of an entry follows a slot 0.9 L wide. Its key is half as
// wide and as high. A line key is 19.2 pt in a slot of 24 pt and a dashed one
// 25.2 pt in 31.5 pt, for any text size and line width. All entries have the
// widest slot and key, so that one drawn line widens the keys of all.
//
// Rows: entries wider than their room wrap, without a limit of lines or an
// ellipsis. All rows are as high as the entry with the most lines, and
// `rowExtra`. The text starts half of that below the top of its row, and the
// key stands at the first line. Entries that do not fit are left out by whole
// rows from the end. An entry that alone is too high shows the lines that fit,
// the last one with an ellipsis.
//
// Right and left: an entry is at most a third of the chart wide, beside filled
// keys `filledInset` less (bounds from the line breaks: 3.2 to 3.4 pt, and -0.7
// to 1.6 pt beside lines). The rows are centred below the title, and `sideEnd`
// stays free at both ends (bounds from the entries left out: 8.3 to 9.3 pt).
//
// Top right: the legend stands `topEdge` below the chart edge or the title, and
// the plot starts at its lower end and ends `topRightMargin` higher than
// otherwise. One that takes more than a third of the height left below `topEdge`
// (bounds from 28 legends: 5.1 to 6.3 pt) stands `topRightMargin` lower beside
// the plot, which then starts lower by as much.
//
// Top and bottom: the entries share one row when 90 % of the chart width holds
// them. That row is 1.2 times as wide as they are, at most those 90 %, and has
// equal gaps between the entries and at its ends. Otherwise every column is as
// wide as the widest entry, with as few rows as possible and then as few
// columns. The rows take half of the height below the title and `rowsRoom`
// (bounds from ten heights: 13.4 to 14.3 pt), a single entry half of it. The
// space of the first row left out stays reserved.

export const OFFICE_LEGEND_PT = {
  rowExtra: 5.9, keyShift: 0.75, textGap: 0.35,
  lineKey: 19.2, lineSlot: 24, dashKey: 25.2, dashSlot: 31.5,
  /** Side legends: beside the entries, between them and the plot (with the
   *  `plotMargin` a chart has without a legend), and at the chart edges. */
  sideBand: 12, plotMargin: 11, rightEdge: 10.5, leftEdge: 7.5, sideEnd: 9,
  filledInset: 3.2,
  topEdge: 5.8, topRightMargin: 6,
  /** Height of the title besides its line boxes (14 and 24 pt titles). */
  titleExtra: 9.6,
  /** What one row, or several, reserve besides their height. */
  oneRowBand: 6, rowsBand: 4.5, rowsRoom: 14,
} as const;

/** Slot and key width per line height of the text, for filled keys. */
export const OFFICE_LEGEND_SLOT_EM = 0.9;
export const OFFICE_LEGEND_KEY_EM = 0.45;

/** Library policy, for charts smaller than any measured: a top or bottom
 *  legend leaves this height, or 70 % of the chart, to the title and plot. */
const MIN_PLOT_BAND_PT = 35;

export interface OfficeLegendInput {
  side: 'r' | 'l' | 't' | 'b';
  topRight: boolean;
  /** Chart size and the height its title takes. */
  w: number;
  h: number;
  titleH: number;
  ptToPx: number;
  slotW: number;
  /** No key is a drawn line. */
  filledKeys: boolean;
  lineHeights: readonly number[];
  /** Lines of one entry in at most `maxTextW`, and the width of the longest. */
  breakLines(index: number, maxTextW: number): { lines: string[]; width: number };
}

export interface OfficeLegendLayout {
  reserveW: number;
  reserveH: number;
  /** Height a top-right legend takes above and below the plot. */
  topH?: number;
  bottomH?: number;
  /** Box of the entries shown, from the top left corner of the chart. */
  box: { x: number; y: number; w: number; h: number };
  /** Entries shown: left edge of the key slot, middle of the first line. */
  cells: Array<{ index: number; x: number; y: number; lineH: number; textW: number; lines: string[]; cut: boolean }>;
}

/** Column count of the rows of top and bottom legends. */
function columnCount(slots: readonly number[], maxW: number): number {
  if (slots.reduce((sum, slot) => sum + slot, 0) <= maxW) return slots.length;
  const columns = Math.max(1, Math.floor(maxW / Math.max(...slots)));
  return Math.ceil(slots.length / Math.ceil(slots.length / columns));
}

/** Left edges of `slots` spread over a row `rowW` wide. */
function spread(slots: readonly number[], left: number, rowW: number): number[] {
  const gap = (rowW - slots.reduce((sum, slot) => sum + slot, 0)) / (slots.length + 1);
  let x = left;
  return slots.map(slot => {
    const at = x + gap;
    x = at + slot;
    return at;
  });
}

export function layoutOfficeLegend(input: OfficeLegendInput): OfficeLegendLayout {
  const { side, w, h, titleH, ptToPx, slotW, lineHeights } = input;
  const pt = OFFICE_LEGEND_PT;
  const count = lineHeights.length;
  const isSide = side === 'r' || side === 'l';
  // 40 % of the chart is library policy: it only cuts charts narrower than any
  // measured, where the fixed margins would leave too little for the plot.
  const maxSlot = Math.max(0, isSide
    ? Math.min(w / 3 - (input.filledKeys ? pt.filledInset * ptToPx : 0), w * 0.4 - pt.sideBand * ptToPx)
    : w * 0.9);
  const entries = lineHeights.map((_, index) => input.breakLines(index, maxSlot - slotW));
  const slots = entries.map(entry => Math.min(maxSlot, slotW + entry.width));
  const widest = Math.max(0, ...slots);
  const extra = pt.rowExtra * ptToPx;
  const below = Math.max(0, h - titleH);
  const textHeights = entries.map((entry, index) => entry.lines.length * lineHeights[index]);
  const textH = Math.max(0, ...textHeights);
  const cell = (index: number, x: number, top: number, maxLines: number) => {
    const { lines } = entries[index];
    return {
      index, x, y: top + extra / 2 + lineHeights[index] / 2,
      lineH: lineHeights[index], textW: slots[index] - slotW,
      lines: lines.slice(0, maxLines), cut: lines.length > maxLines,
    };
  };
  const wholeLines = (room: number) => Math.max(1, Math.floor(room / Math.max(...lineHeights)));

  if (isSide) {
    const reserveW = Math.min(w * 0.4, widest + pt.sideBand * ptToPx);
    const x = side === 'l'
      ? pt.leftEdge * ptToPx : w - pt.rightEdge * ptToPx - widest;
    const room = Math.max(0, below - 2 * pt.sideEnd * ptToPx);
    const whole = textH + extra <= room;
    const maxLines = whole ? Infinity : wholeLines(room);
    const rowH = extra + (whole ? textH : maxLines * Math.max(0, ...lineHeights));
    const shown = Math.min(count, Math.max(1, Math.floor(room / rowH)));
    const boxH = Math.min(below, shown * rowH);
    const low = boxH <= (below - pt.topEdge * ptToPx) / 3;
    const margin = pt.topRightMargin * ptToPx;
    const y = titleH + (input.topRight
      ? Math.min(pt.topEdge * ptToPx + (low ? 0 : margin), below - boxH) : (below - boxH) / 2);
    return {
      reserveW, reserveH: 0,
      ...(input.topRight ? { topH: low ? boxH : margin, bottomH: low ? margin : 0 } : {}),
      box: { x, y, w: widest, h: boxH },
      cells: entries.slice(0, shown).map((_, index) => cell(index, x, y + index * rowH, maxLines)),
    };
  }

  // Library policy for charts smaller than any measured, see above.
  const cap = Math.max(h * 0.3, below - MIN_PLOT_BAND_PT * ptToPx);
  const whole = textH <= below / 2;
  let maxLines = whole ? Infinity : wholeLines(below / 2);
  let rowH = extra + (whole ? textH : maxLines * Math.max(0, ...lineHeights));
  const columns = Math.max(1, columnCount(slots, maxSlot));
  const rowCount = Math.ceil(count / columns);
  const band = (rows: number) => rows * rowH
    + (rows === 1 ? pt.oneRowBand : pt.rowsBand) * ptToPx;
  let shown = whole
    ? Math.min(rowCount, Math.max(1, Math.floor((below / 2 + pt.rowsRoom * ptToPx) / rowH))) : 1;
  let reserveH = 0;
  let margin = pt.topEdge * ptToPx;
  if (count === 0) shown = 0;
  else if (band(1) > cap) {
    // Not even one row with its margins: as many of its lines as fit alone.
    maxLines = Math.floor((cap - extra) / Math.max(...lineHeights));
    shown = maxLines > 0 ? 1 : 0;
    rowH = Math.min(rowH, extra + maxLines * Math.max(...lineHeights));
    reserveH = shown * rowH;
    margin = 0;
  } else {
    while (band(shown) > cap) shown--;
    reserveH = shown < rowCount && whole
      ? Math.min(band(shown + 1), Math.max(band(shown), below - MIN_PLOT_BAND_PT * ptToPx))
      // The last row takes only the lines it has.
      : band(shown) - (shown > 1
        ? textH - Math.max(...textHeights.slice((rowCount - 1) * columns)) : 0);
  }
  const visible = slots.slice(0, shown * columns);
  const total = visible.reduce((sum, slot) => sum + slot, 0);
  const boxW = shown > 1 ? columns * widest : Math.min(maxSlot, 1.2 * total);
  const x = (w - boxW) / 2;
  const y = side === 't' ? titleH + margin : h - reserveH;
  const lefts = shown > 1
    ? visible.map((_, index) => x + (index % columns) * widest) : spread(visible, x, boxW);
  return {
    reserveW: 0, reserveH, box: { x, y, w: boxW, h: shown * rowH },
    cells: visible.map((_, index) =>
      cell(index, lefts[index], y + Math.floor(index / columns) * rowH, maxLines)),
  };
}
