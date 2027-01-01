// Classic chart axis helpers.
import { categoryTickLabeler } from '../category-tick-label.js';
import type { ChartAxisNumberFormat, ChartDisplayUnits, ChartLabelBox, ChartManualLayout, ChartModel, ChartRect, SecondaryValueAxis } from '../../types/chart';
import { isCrossBetween, resolveGridline } from '../axis-style.js';
import { categorySlotFraction, categorySlots, trendlineSlots, type CategorySlots } from '../category-slots.js';
import { planDateCategoryAxis } from '../date-axis.js';
import { categoryLabelAnchorFraction, categoryLabelOffsetPx } from '../category-spacing.js';
import { chartFormatSections, type ChartFormatSections, formatCategoryLabel, formatChartVal, formatChartValWithCode } from '../chart-number-format.js';
import type { ChartLabelText } from '../chart-number-format.js';
import { axisTitleBreakThicknessPx, axisTitleFontPx, axisTitleMargin, axisTitleRotationRad, chartTextFontSizePx, chartTitleSizeHpt, plotBottomPadPx, resolveManualLayoutRect } from '../layout.js';
import type { ChartAxisTitleSide, ChartFrame, ChartPad } from '../layout.js';
import { elideToWidth } from '../text-elide.js';
import { authoredExtraLinesHeight, authoredLineCount, authoredTextLines, axisLabelLineHeightPx, fillAuthoredText, fillAuthoredTextDownward, measureAuthoredTextWidth } from '../chart-text-lines.js';
import type { ChartExStyle } from './chartex-style.js';
import { paintChartLabelBox, titleFrameRect } from '../label-box.js';
import { chartModelIsChartEx, rawLinkedChartStyleRole } from '../effective-style.js';
import { automaticPercentMajorUnit, planNumericValueAxis, type HorizontalTickLabels } from '../axis-scale.js';
import { clamp, dashPatternForPreset, setPresetLineDash } from './geometry.js';
import { chartFontCss, chartFontFamily, textLineBox } from './fonts.js';
import type { TextLineBox } from './fonts.js';
import { effectiveLinkedLabelBox } from './style-roles.js';


export function drawAxisTick(
  ctx: CanvasRenderingContext2D,
  mode: string | null | undefined,
  axis: 'val' | 'cat',
  anchorXOrY: number,
  perpendicular: number,
  color?: string,
  lineWidth?: number,
  // For a vertical value axis "outside" is to the LEFT (the axis sits on the
  // left). A secondary value axis sits on the RIGHT, where "outside" points
  // right — pass `opposite` to flip the out/in direction.
  opposite = false,
  lineHidden = false,
  level: 'major' | 'minor' = 'major',
  ptToPx = 1,
  dash?: string | null,
  /** See {@link axisTickSideLengthPx}. */
  labelAscentPx?: number,
): void {
  // Axis shape properties style both the rule and its tick marks. An authored
  // `<a:ln><a:noFill/>` therefore suppresses the ticks too, while labels and
  // gridlines remain independently visible.
  if (lineHidden || mode === 'none' || !mode) return;
  const sideLen = axisTickSideLengthPx(mode, level, lineWidth, ptToPx, labelAscentPx);
  const prevS = ctx.strokeStyle;
  const prevW = ctx.lineWidth;
  const prevDash = ctx.getLineDash?.() ?? [];
  ctx.strokeStyle = color ?? '#888';
  ctx.lineWidth = lineWidth ?? 1;
  const prevCap = ctx.lineCap;
  setPresetLineDash(ctx, dash);
  ctx.beginPath();
  if (axis === 'val') {
    // val axis is vertical (x = anchor, y varies). Ticks extend horizontally;
    // `outSign` points away from the plot (left for a left axis, right for a
    // right/secondary axis).
    const x0 = anchorXOrY;
    const y = perpendicular;
    const outSign = opposite ? 1 : -1;
    const outer = mode === 'out' || mode === 'cross' ? outSign * sideLen : 0;
    const inner = mode === 'in' || mode === 'cross' ? -outSign * sideLen : 0;
    ctx.moveTo(x0 + outer, y);
    ctx.lineTo(x0 + inner, y);
  } else {
    // cat axis is horizontal (y = anchor, x varies). Ticks extend vertically.
    const y0 = anchorXOrY;
    const xc = perpendicular;
    const outSign = opposite ? -1 : 1;
    const outer = mode === 'out' || mode === 'cross' ? outSign * sideLen : 0;
    const inner = mode === 'in' || mode === 'cross' ? -outSign * sideLen : 0;
    ctx.moveTo(xc, y0 + outer);
    ctx.lineTo(xc, y0 + inner);
  }
  ctx.stroke();
  ctx.strokeStyle = prevS;
  ctx.lineWidth = prevW;
  ctx.setLineDash(prevDash);
  ctx.lineCap = prevCap;
}


export function strokeAxisSegment(
  ctx: CanvasRenderingContext2D,
  x1: number,
  y1: number,
  x2: number,
  y2: number,
  color: string,
  lineWidth: number,
  dash?: string | null,
): void {
  const previousDash = ctx.getLineDash?.() ?? [];
  const resolvedDash = dashPatternForPreset(dash ?? undefined, lineWidth);
  const dashChanged = resolvedDash.length !== previousDash.length
    || resolvedDash.some((value, index) => value !== previousDash[index]);
  ctx.strokeStyle = color;
  ctx.lineWidth = lineWidth;
  if (dashChanged) ctx.setLineDash(resolvedDash);
  const previousCap = ctx.lineCap;
  ctx.lineCap = 'butt';
  ctx.beginPath();
  ctx.moveTo(x1, y1);
  ctx.lineTo(x2, y2);
  ctx.stroke();
  if (dashChanged) ctx.setLineDash(previousDash);
  ctx.lineCap = previousCap;
}


/** Length of an axis tick mark on each side of the axis rule that it occupies.
 *
 *  Classic 2-D and surface axes pass `labelAscentPx` ({@link axisLabelAscentPx}).
 *  Measured in Office vector exports, whatever the line width and chart size:
 *  - a major tick is 1/3 of the label font's ascent: Noto Sans 7, 8 and 14 pt,
 *    Calibri 10 pt (Word) and 18 pt (PowerPoint), Aptos Narrow 10 pt, Arial
 *    Bold 12 pt and Calibri Italic 12 pt (Excel);
 *  - a minor tick is 3/4 of the major one;
 *  - `cross` has that length on both sides (the last three faces).
 *  Inferred: other faces and axis types follow the same rule.
 *
 *  ChartEx axes omit it: their exports show 6 pt and 4 pt ticks, which here
 *  still grow with an unusually thick axis rule, and `cross` halves that total. */
export function axisTickSideLengthPx(
  mode: string | null | undefined,
  level: 'major' | 'minor',
  lineWidth: number | undefined,
  ptToPx: number,
  labelAscentPx?: number,
): number {
  if (labelAscentPx != null) return labelAscentPx / 3 * (level === 'minor' ? 0.75 : 1);
  const baseLen = (level === 'minor' ? 4 : 6) * ptToPx;
  const total = lineWidth ? Math.max(baseLen, lineWidth + 2 * ptToPx) : baseLen;
  return mode === 'cross' ? total / 2 : total;
}


type AxisLabelFont = Pick<SecondaryValueAxis, 'fontFace' | 'fontBold' | 'fontItalic'>;

/** CSS font of an axis's tick labels. */
export function axisLabelFontCss(chart: ChartModel, axis: 'cat' | 'val' | AxisLabelFont, fontPx: number): string {
  const font: AxisLabelFont = axis === 'cat'
    ? { fontFace: chart.catAxisFontFace, fontBold: chart.catAxisFontBold, fontItalic: chart.catAxisFontItalic }
    : axis === 'val'
      ? { fontFace: chart.valAxisFontFace, fontBold: chart.valAxisFontBold, fontItalic: chart.valAxisFontItalic }
      : axis;
  return chartFontCss(
    fontPx, chartFontFamily(chart, font.fontFace, 'minor'), font.fontBold ?? false, font.fontItalic ?? false,
  );
}

/** Font box of the face that draws an axis's tick labels. It sets the length of
 *  the classic ticks and the space of the labels. Undefined for ChartEx, whose
 *  ticks do not follow the font and whose label space is unmeasured. */
export function axisLabelBox(
  ctx: CanvasRenderingContext2D, chart: ChartModel, axis: 'cat' | 'val' | AxisLabelFont | null | undefined,
): TextLineBox | undefined {
  return chartModelIsChartEx(chart)
    ? undefined : textLineBox(ctx, axisLabelFontCss(chart, axis ?? {}, 1));
}

/** The ascent of {@link axisLabelBox} in px.
 *
 *  `fontPx` is the size of {@link axisLabelPx} also where a painter draws
 *  unsized labels in a fixed pixel range, so that ticks follow the chart scale. */
export function axisLabelAscentPx(
  ctx: CanvasRenderingContext2D,
  chart: ChartModel,
  axis: 'cat' | 'val' | AxisLabelFont | null | undefined,
  fontPx: number,
): number | undefined {
  const box = axisLabelBox(ctx, chart, axis);
  return box && box.ascent * fontPx;
}


/** Automatic space of the tick labels and titles of the axes of classic 2-D
 *  charts, in pt. ECMA-376 leaves it to the application (§21.2.2.88). Measured in
 *  PDFs of Word for Windows: 140 column, bar, line, area, scatter and stock
 *  charts, 180 to 720 pt wide and 108 to 432 pt high, with 8 to 20 pt labels in
 *  six fonts. `L` is the line height of a text, the ascent and descent of its font.
 *
 *  - Labels stand `edge` from the edge of the chart or from the legend or title
 *    there.
 *  - Between them and the axis are L / 2 below or above the plot, 3 L / 4 beside
 *    it, and `rule`. L / 4 of that is `<c:lblOffset>` 100. Tick marks and the
 *    width of the axis line do not change it.
 *  - An edge without labels keeps `margin`, or `titleMargin` beside an axis title
 *    or a data table. The ends of a vertical value axis keep `labelRise` and half a line where that
 *    is more. A label that reaches over the end of a horizontal axis adds that
 *    length.
 *  - An axis title takes `title` and its lines, which stand `titleEdge` from the
 *    edge.
 *  - Names beside horizontal bars wrap `nameEdge` before the edge of the chart
 *    (35 Excel controls with fixed plots). */
export const OFFICE_AXIS_PT = {
  edge: 6.1, rule: 0.5, margin: 11, labelRise: 5, title: 9, titleEdge: 12.3, titleMargin: 5, nameEdge: 1.1,
} as const;

/** Points between the labels of one axis and the rule of a second axis outside
 *  them (Word control exports of horizontal bars on two axis pairs). */
export const AXIS_PAIR_PITCH_PT = 1;

/** Distance from the axis rule to the font box of its tick labels. ChartEx
 *  charts, without a `box`, keep `chartExGapPx`. */
export function tickLabelGapPx(
  box: TextLineBox | undefined, fontPx: number, side: 'beside' | 'below', ptToPx: number,
  chartExGapPx: number, offsetPercent?: number | null,
): number {
  if (!box) return categoryLabelOffsetPx(chartExGapPx, offsetPercent);
  const quarter = box.height * fontPx / 4;
  return quarter * (side === 'beside' ? 2 : 1) + categoryLabelOffsetPx(quarter, offsetPercent)
    + OFFICE_AXIS_PT.rule * ptToPx;
}

/** Space between an axis and the chart edge for labels `extent` px deep. */
export function tickLabelBandPx(gapPx: number, extent: number, ptToPx: number): number {
  return OFFICE_AXIS_PT.edge * ptToPx + extent + gapPx;
}

/** Y of the first line of labels below a horizontal axis, or of the last line of
 *  labels above it, in the text baseline this sets. */
export function horizontalTickLabelY(
  ctx: CanvasRenderingContext2D, box: TextLineBox | undefined, fontPx: number,
  ruleY: number, gapPx: number, above: boolean,
): number {
  ctx.textBaseline = box ? 'alphabetic' : above ? 'bottom' : 'top';
  const ascent = box ? box.ascent * fontPx : 0;
  return above ? ruleY - gapPx - (box ? box.height * fontPx - ascent : 0) : ruleY + gapPx + ascent;
}

/** Widths of tick labels in the font of their axis. */
export function tickLabelWidthsPx(
  ctx: CanvasRenderingContext2D, chart: ChartModel, axis: 'cat' | 'val' | AxisLabelFont,
  fontPx: number, labels: readonly string[],
): number[] {
  if (labels.length === 0) return [];
  const previous = ctx.font;
  ctx.font = axisLabelFontCss(chart, axis, fontPx);
  const widths = labels.map(label => measureAuthoredTextWidth(ctx, label));
  ctx.font = previous;
  return widths;
}

/** The labels of a horizontal axis for the choice of its unit. */
export function horizontalTickLabels(
  ctx: CanvasRenderingContext2D, chart: ChartModel, axis: 'cat' | 'val' | AxisLabelFont,
  fontPx: number, ptToPx: number, roomPx: number, format: (value: number) => string,
): HorizontalTickLabels {
  return {
    fontPt: fontPx / ptToPx,
    roomPt: roomPx / ptToPx,
    widthPt: values => Math.max(
      0, ...tickLabelWidthsPx(ctx, chart, axis, fontPx, values.map(format)),
    ) / ptToPx,
  };
}

/** Tick labels and axis title on one side of an automatic classic 2-D plot. */
export interface PlotSideAxis {
  /** {@link tickLabelBandPx} of the labels, 0 without labels. */
  band?: number;
  /** Share of the plot between that side and the rule the labels stand at. */
  inside?: number;
  /** Extent of the title from {@link axisTitleExtentPx}, 0 without a title. */
  title?: number;
  /** A data table stands on that side. */
  table?: boolean;
}

export interface TurnedLabelHang { at: number; left: number; right: number }

/** Space that turned labels need at the left (0) or right (1) of a plot, which
 *  shares `length` px with it: their places move as the plot shrinks. */
export function turnedLabelSpacePx(
  hangs: readonly TurnedLabelHang[], side: 0 | 1, length: number, edgePx: number,
): number {
  let space = 0;
  for (const hang of hangs) {
    const inside = side === 0 ? hang.at : 1 - hang.at;
    if (inside < 1) space = Math.max(space, ((side === 0 ? hang.left : hang.right) + edgePx - inside * length) / (1 - inside));
  }
  // Library policy: the plot keeps more than a third.
  return Math.min(length * 0.4, space);
}

/** Space that axes take on two opposite sides of an automatic plot, out of `size`
 *  px. `reach` is how far labels of the other axis reach over each side, `lineH`
 *  the line height of labels centred on both. Turned labels of the other axis,
 *  `hangs`, may use the margin up to its outer edge (control chart-2332-turned);
 *  `hangSize` is the size without legends. */
export function plotSideSpacePx(
  size: number, ptToPx: number, sides: readonly [PlotSideAxis, PlotSideAxis],
  { reach = [0, 0], lineH = 0, hangs = [], hangSize = size }: {
    reach?: readonly [number, number]; lineH?: number; hangs?: readonly TurnedLabelHang[]; hangSize?: number;
  } = {},
): { labels: number; title: number }[] {
  const spaces = sides.map(({ band = 0, inside = 0, title = 0, table = false }, index) => {
    const beside = title > 0 || table;
    // Library policy: a chart under 44 pt, unmeasured, keeps half for its plot.
    const margin = reach[index] + Math.min(size / 4, Math.max(
      (beside ? OFFICE_AXIS_PT.titleMargin : OFFICE_AXIS_PT.margin) * ptToPx,
      lineH > 0 && !beside ? OFFICE_AXIS_PT.labelRise * ptToPx + lineH / 2 : 0,
    ));
    return {
      // Labels at a rule inside the plot use the plot beside it, which is about
      // 70 % of the chart.
      labels: Math.max(margin, band - inside * size * 0.7),
      title: title > 0 ? axisTitleBandPx(title, ptToPx) : 0,
    };
  });
  for (const index of hangs.length > 0 ? [0, 1] as const : []) {
    const space = spaces[index], other = spaces[1 - index];
    space.labels = Math.max(space.labels, turnedLabelSpacePx(
      hangs, index, hangSize - other.labels - other.title, OFFICE_AXIS_PT.edge * ptToPx,
    ) - space.title);
  }
  return spaces;
}

/** {@link HorizontalTickLabels.roomPt} in px: `size` is the width without legends,
 *  `titles` the extents of the axis titles at the left and right. */
export function horizontalLabelRoomPx(size: number, ptToPx: number, titles: readonly [number, number]): number {
  const [left, right] = plotSideSpacePx(size, ptToPx, [{ title: titles[0] }, { title: titles[1] }]);
  return size - left.labels - left.title - right.labels - right.title;
}

/** Top and bottom pad of such a plot, below `topH` of title and legend and above
 *  `bottomH` of legend and data table. */
export function plotVerticalPads(
  h: number, ptToPx: number, sides: { bottom: PlotSideAxis; top: PlotSideAxis; lineH: number },
  topH: number, bottomH: number,
): { t: number; b: number } {
  const [bottom, top] = plotSideSpacePx(h, ptToPx, [sides.bottom, sides.top], sides);
  const t = topH + top.title + top.labels;
  return { t, b: plotBottomPadPx(h, t, bottom.labels, bottomH + bottom.title, ptToPx) };
}

/** How far labels centred on a horizontal axis, about 70 % of the chart width
 *  `w` long, reach over its ends: `[position from 0 to 1, text]`. */
export function tickLabelReachPx(
  ctx: CanvasRenderingContext2D, chart: ChartModel, axis: 'cat' | 'val', fontPx: number,
  labels: readonly (readonly [number, string])[], w: number, maxLabelW = Infinity,
): [number, number] {
  const widths = tickLabelWidthsPx(ctx, chart, axis, fontPx, labels.map(([, text]) => text));
  const over = (distance: (at: number) => number): number => Math.max(
    0, ...labels.map(([at], index) => Math.min(widths[index], maxLabelW) / 2 - distance(at) * w * 0.7),
  );
  return [over(at => at), over(at => 1 - at)];
}

/** The same for category labels, which stand on the ends of the axis with
 *  `crossBetween="midCat"` (§21.2.2.32) and are at most as wide as an interval. */
export function categoryLabelReachPx(
  ctx: CanvasRenderingContext2D, chart: ChartModel, categories: readonly string[], numeric: boolean | undefined,
  fontPx: number, w: number,
): [number, number] {
  const last = categories.length - 1;
  const slots = categorySlots(chart, categories.length);
  if (last < 0 || slots.count < 2 || isCrossBetween(chart) || chart.catAxisIsDate === true || catLabelRotationRad(chart) !== 0) return [0, 0];
  const skip = Math.max(1, Math.floor(chart.catAxisTickLabelSkip ?? 1));
  const labelAt = categoryTickLabeler(chart, categories, numeric);
  const label = (index: number): [number, string] => [
    categorySlotFraction(slots, index, false, catAxisReversed(chart)),
    labelAt(index).text,
  ];
  return tickLabelReachPx(
    ctx, chart, 'cat', fontPx, [label(0), label(last - last % skip)], w, w * 0.7 * skip / (slots.count - 1),
  );
}

type TurnedDateTicks = readonly { serial: number; labelFraction: number }[];

function dateTickText(chart: ChartModel, serial: number): string {
  return formatCategoryLabel(
    String(serial), chart.catAxisFormatCode, chart.date1904, chartFormatSections(chart, 'catAxisFormat'), true, chart.regionalFormat,
  );
}

function turnedCategoryLabels(
  chart: ChartModel, categories: readonly string[], numeric: boolean | undefined,
): string[] {
  const skip = Math.max(1, Math.floor(chart.catAxisTickLabelSkip ?? 1));
  const labelAt = categoryTickLabeler(chart, categories, numeric);
  return categories.flatMap((_, index) => index % skip ? [] : [labelAt(index).text]);
}

/** How far turned labels reach to the left and right of their places on a
 *  horizontal axis (0 to 1); see {@link drawRotatedCatLabel}. */
export function turnedLabelHangs(
  ctx: CanvasRenderingContext2D, chart: ChartModel, categories: readonly string[], numeric: boolean | undefined,
  fontPx: number,
  { above, maxWidthPx, datePlans }: { above: boolean; maxWidthPx: number; datePlans: readonly TurnedDateTicks[] },
): TurnedLabelHang[] {
  const angle = catLabelRotationRad(chart);
  if (angle === 0) return [];
  // Dates have about one length, so the outer ones decide.
  const dates = datePlans.length > 0
    ? datePlans.flatMap(ticks => ticks.filter((_, index) => index === 0 || index === ticks.length - 1)) : null;
  const skip = Math.max(1, Math.floor(chart.catAxisTickLabelSkip ?? 1));
  const texts = dates ? dates.map(tick => dateTickText(chart, tick.serial)) : turnedCategoryLabels(chart, categories, numeric);
  const slots = categorySlots(chart, categories.length);
  const toRight = turnedLabelStartsAtTick(angle, above);
  return tickLabelWidthsPx(ctx, chart, 'cat', fontPx, texts).map((width, index) => {
    const along = Math.cos(angle) * Math.min(width, maxWidthPx);
    const across = Math.abs(Math.sin(angle)) * axisLabelLineHeightPx(fontPx) * authoredTextLines(texts[index]).length / 2;
    return {
      at: dates ? dates[index].labelFraction : categoryLabelAnchorFraction(
        slots.before + index * skip, slots.count, isCrossBetween(chart), catAxisReversed(chart), chart.catAxisLabelAlignment,
      ).fraction,
      left: across + (toRight ? 0 : along), right: across + (toRight ? along : 0),
    };
  });
}

/** Room for category labels beside a horizontal axis, `lineH` for a flat line.
 *  Word gives labels turned by -90° their whole length, PowerPoint does the same
 *  for either sign (control chart-2332-turned). `heightPx` is the plot and its
 *  labels, `w` the chart width. `extraPx` is the room beyond a flat line:
 *  PowerPoint keeps the value steps of the plot without it (same control, except
 *  below an axis title, where it has finer steps yet). `datePlans` are the ticks
 *  of a date axis: an automatic interval follows from the length of the axis, not
 *  known yet, so they cover the usual ones. */
export function categoryLabelDepth(
  ctx: CanvasRenderingContext2D, chart: ChartModel, categories: readonly string[], numeric: boolean | undefined,
  fontPx: number, lineH: number, heightPx: number, w: number,
  planDates: (axisPx: number) => { majorTicks: TurnedDateTicks } | null,
): { depth: number; maxWidthPx: number; extraPx: number; datePlans: TurnedDateTicks[] } {
  const angle = Math.abs(catLabelRotationRad(chart));
  if (!(angle > 0)) return { depth: lineH, maxWidthPx: Infinity, extraPx: 0, datePlans: [] };
  // PowerPoint shortens a label whose middle line takes more than about 0.4 of
  // the height. That gives its texts at 45 degrees with 7 pt; with 14 pt it cuts
  // up to two letters more. Unmeasured library policy: 0.3 of the width at flat
  // angles.
  const maxWidthPx = Math.max(0, Math.min(
    (heightPx * 0.4 - Math.cos(angle) * lineH / 2) / Math.sin(angle), w * 0.3 / Math.cos(angle),
  ));
  const datePlans = chart.catAxisIsDate === true
    ? [0.6, 0.7, 0.8, 0.9, 0.95].map(share => planDates(share * w)?.majorTicks ?? []).filter(ticks => ticks.length > 0) : [];
  const labels = datePlans.length > 0
    ? [...new Set(datePlans.flatMap(ticks => ticks.map(tick => tick.serial)))].map(serial => dateTickText(chart, serial))
    : turnedCategoryLabels(chart, categories, numeric);
  const length = tickLabelWidthsPx(ctx, chart, 'cat', fontPx, labels).reduce((a, b) => Math.max(a, b), 0);
  const depth = Math.sin(angle) * Math.min(length, maxWidthPx) + Math.cos(angle) * lineH;
  return { depth, maxWidthPx, extraPx: Math.max(0, depth - lineH), datePlans };
}

/** The title of one axis. */
export interface AxisTitleText {
  text: string | null | undefined;
  sizeHpt: number | null | undefined;
  face: string | null | undefined;
  bold: boolean | null | undefined;
  italic: boolean | null | undefined;
  rotation: number | null | undefined;
  verticalMode: ChartModel['catAxisTitleVerticalMode'];
}

/** Longest line of an axis title and largest height of its lines, as shares of the
 *  chart along the axis and across it, whatever the direction of the text and the
 *  size of the plot, which the title may pass. Longer text wraps, and more lines
 *  end with an ellipsis. (66 Excel controls of 8 and 12 pt, both axis groups, fixed
 *  and automatic plots: 0.757 of the chart fits along the axis and 0.776 does not,
 *  0.174 across it and three lines of 0.179 do not. A turn between 0 and 90 degrees is inferred.) */
const AXIS_TITLE_ALONG = 0.77;
const AXIS_TITLE_ACROSS = 0.175;
/** What the box of a title adds to each end of its text (the same controls). */
const AXIS_TITLE_INSET_PT = 3;

function wrapAxisTitle(
  ctx: CanvasRenderingContext2D, chart: ChartModel, title: AxisTitleText, side: ChartAxisTitleSide,
  w: number, h: number, ptToPx: number,
): string | null {
  if (!title.text) return title.text ?? null;
  const [along, across] = axisTitleTurn(side, title.rotation, title.verticalMode);
  const maxAlong = (side === 'horizontal' ? w : h) * AXIS_TITLE_ALONG;
  const maxAcross = (side === 'horizontal' ? h : w) * AXIS_TITLE_ACROSS;
  // A direction the text does not take sets no limit.
  const within = (size: number, share: number): number => share > 1e-6 ? size / share : Infinity;
  const fontPx = axisTitleFontPx(title.sizeHpt, ptToPx);
  const css = axisTitleCss(chart, title, fontPx);
  const maxWidth = Math.max(fontPx, Math.min(within(maxAlong, along), within(maxAcross, across)));
  const maxHeight = Math.min(within(maxAcross, along), within(maxAlong, across));
  ctx.save();
  ctx.font = css;
  const text = measureAuthoredTextWidth(ctx, title.text) <= maxWidth ? title.text : cutLabelLines(
    ctx, wrapMeasuredText(ctx, title.text, maxWidth),
    Math.max(1, Math.floor(maxHeight / axisTitleLinePx(ctx, css, fontPx))), maxWidth,
  ).join('\n');
  ctx.restore();
  return text;
}

/** The chart with authored line breaks where Office wraps its axis titles, so that
 *  every later step finds their lines. Classic 2-D charts. */
export function withWrappedAxisTitles(
  ctx: CanvasRenderingContext2D, chart: ChartModel, w: number, h: number, ptToPx: number,
): ChartModel {
  const [catSide, valSide, secondValSide]: ChartAxisTitleSide[] = /BarH/.test(chart.chartType)
    ? ['left', 'horizontal', 'horizontal'] : ['horizontal', 'left', 'right'];
  const { secondaryCatAxis, secondaryValAxis } = chart;
  const wrap = (title: AxisTitleText, side: ChartAxisTitleSide) => wrapAxisTitle(ctx, chart, title, side, w, h, ptToPx);
  const catAxisTitle = wrap(primaryAxisTitleText(chart, 'cat'), catSide);
  const valAxisTitle = wrap(primaryAxisTitleText(chart, 'val'), valSide);
  const secondCat = secondaryCatAxis && wrap(secondaryAxisTitleText(secondaryCatAxis), catSide);
  const secondVal = secondaryValAxis && wrap(secondaryAxisTitleText(secondaryValAxis), secondValSide);
  if (catAxisTitle === (chart.catAxisTitle ?? null) && valAxisTitle === (chart.valAxisTitle ?? null)
    && (secondCat ?? null) === (secondaryCatAxis?.title ?? null)
    && (secondVal ?? null) === (secondaryValAxis?.title ?? null)) return chart;
  return {
    ...chart, catAxisTitle, valAxisTitle,
    ...(secondaryCatAxis ? { secondaryCatAxis: { ...secondaryCatAxis, title: secondCat ?? null } } : {}),
    ...(secondaryValAxis ? { secondaryValAxis: { ...secondaryValAxis, title: secondVal ?? null } } : {}),
  };
}

export function secondaryAxisTitleText(axis: SecondaryValueAxis): AxisTitleText {
  return {
    text: axis.title, sizeHpt: axis.titleFontSizeHpt, face: axis.titleFontFace, bold: axis.titleFontBold,
    italic: axis.titleFontItalic, rotation: axis.titleRotation, verticalMode: axis.titleVerticalMode,
  };
}

function primaryAxisTitleText(chart: ChartModel, axis: 'cat' | 'val'): AxisTitleText {
  return {
    text: chart[`${axis}AxisTitle`], sizeHpt: chart[`${axis}AxisTitleFontSizeHpt`],
    face: chart[`${axis}AxisTitleFontFace`], bold: chart[`${axis}AxisTitleFontBold`],
    italic: chart[`${axis}AxisTitleFontItalic`], rotation: chart[`${axis}AxisTitleRotation`],
    verticalMode: chart[`${axis}AxisTitleVerticalMode`],
  };
}

function axisTitleCss(chart: ChartModel, title: AxisTitleText, fontPx: number): string {
  return chartFontCss(
    fontPx, chartFontFamily(chart, title.face, 'major'), title.bold ?? true, title.italic ?? false,
  );
}

function axisTitleLinePx(ctx: CanvasRenderingContext2D, css: string, fontPx: number): number {
  return textLineBox(ctx, css).height * fontPx;
}

/** Extent of an automatic axis title across its axis, 0 without a title. */
export function axisTitleExtentPx(
  ctx: CanvasRenderingContext2D, chart: ChartModel, title: AxisTitleText, side: ChartAxisTitleSide, ptToPx: number,
): number {
  if (!title.text) return 0;
  const fontPx = axisTitleFontPx(title.sizeHpt, ptToPx);
  const css = axisTitleCss(chart, title, fontPx);
  const [along, across] = axisTitleTurn(side, title.rotation, title.verticalMode);
  let extent = along * authoredLineCount(title.text) * axisTitleLinePx(ctx, css, fontPx);
  if (across > 1e-6) {
    const previous = ctx.font;
    ctx.font = css;
    extent += across * measureAuthoredTextWidth(ctx, title.text);
    ctx.font = previous;
  }
  return extent;
}

/** Shares of a title's direction along its axis and across it. */
function axisTitleTurn(
  side: ChartAxisTitleSide, rotation: number | null | undefined, verticalMode: ChartModel['catAxisTitleVerticalMode'],
): [number, number] {
  const rad = axisTitleRotationRad(side, rotation, verticalMode);
  const shares: [number, number] = [Math.abs(Math.cos(rad)), Math.abs(Math.sin(rad))];
  return side === 'horizontal' ? shares : [shares[1], shares[0]];
}

/** Extents of the primary axis titles, see {@link axisTitleExtentPx}. */
export interface AxisTitleExtents {
  cat: number;
  val: number;
  /** Height the lines after the first of a category title take from the plot, but
   *  not from the scale of the value axis (13 Excel controls; Word too leaves more
   *  steps than fit above such a title). */
  catExtraH: number;
}
export function primaryAxisTitleExtents(
  ctx: CanvasRenderingContext2D, chart: ChartModel, ptToPx: number, horizontalValueAxis = false,
): AxisTitleExtents {
  const extent = (axis: 'cat' | 'val'): number => axisTitleExtentPx(
    ctx, chart, primaryAxisTitleText(chart, axis), (axis === 'val') === horizontalValueAxis ? 'horizontal' : 'left', ptToPx,
  );
  const cat = extent('cat');
  return {
    cat, val: extent('val'),
    catExtraH: horizontalValueAxis || !chart.catAxisTitle || authoredLineCount(chart.catAxisTitle) < 2 ? 0
      : cat - axisTitleExtentPx(ctx, chart, { ...primaryAxisTitleText(chart, 'cat'), text: authoredTextLines(chart.catAxisTitle)[0] }, 'horizontal', ptToPx),
  };
}

/** Space of a title of that extent. */
export function axisTitleBandPx(extent: number, ptToPx: number): number {
  return extent + OFFICE_AXIS_PT.title * ptToPx;
}

/** The part of the space below the plot, down to its outer edge, that moves below
 *  a second category axis there: the title and the margin outside the labels.
 *  Office puts both titles below both axes, that of the first axis first (control
 *  two-axis-titles-r1). */
export function belowSecondAxisPx(hasLabels: boolean, titleExtent: number, ptToPx: number): number {
  return (hasLabels ? OFFICE_AXIS_PT.edge * ptToPx : 0) + (titleExtent > 0 ? axisTitleBandPx(titleExtent, ptToPx) : 0);
}

/** Distance from the edge of the chart, or of the legend there, to the centre of
 *  an axis title. */
export function axisTitleCentrePx(extent: number, ptToPx: number): number {
  return OFFICE_AXIS_PT.titleEdge * ptToPx + extent / 2;
}

/** The same place counted from the plot, over labels that take `labelsW`. */
export function axisTitleCentreFromPlotPx(labelsW: number, extent: number, ptToPx: number): number {
  return Math.max(labelsW, OFFICE_AXIS_PT.titleMargin * ptToPx) + axisTitleBandPx(extent, ptToPx)
    - axisTitleCentrePx(extent, ptToPx);
}


/** Distance an axis tick occupies outside the plot-side axis rule. */
export function axisTickOutwardExtentPx(
  mode: string | null | undefined,
  level: 'major' | 'minor',
  lineWidth: number | undefined,
  ptToPx: number,
  labelAscentPx?: number,
): number {
  if (mode !== 'out' && mode !== 'cross') return 0;
  return axisTickSideLengthPx(mode, level, lineWidth, ptToPx, labelAscentPx);
}


/** Stroke one horizontal value-axis gridline spanning the plot width at `gy`.
 *  Extracted from the identical stroke the column-bar, line and area renderers
 *  each emitted inline. `isZero` is the caller's "this is the value-0 line"
 *  predicate (`si === 0` / `v === 0`). Callers set their own font/label
 *  BEFORE/AFTER this call, which is why those (drifted) parts stay at the call
 *  sites. Scatter is deliberately NOT a caller — it has no baseline special-case.
 *
 *  `grid` is the resolved `{ color, width }` from `resolveGridline` (the file's
 *  `<c:majorGridlines><c:spPr><a:ln>` or the faint `#e0e0e0`/0.5 px default).
 *  When the file supplies NO explicit gridline color (`grid.explicit === false`)
 *  the historical baseline emphasis applies: the value-0 line is a darker
 *  `#aaa` 1 px rule. When the file DOES pin a gridline color, PowerPoint strokes
 *  every major gridline in that one color/width uniformly, so the zero-line
 *  override is suppressed. Omitting `grid` reproduces the pre-CH-gridline
 *  default exactly (byte-stable for callers that haven't resolved a style). */
export function strokeValueGridlineH(
  ctx: CanvasRenderingContext2D,
  px0: number,
  pw: number,
  gy: number,
  isZero: boolean,
  grid?: { color: string; width: number; explicit: boolean; dash: number[] },
): void {
  if (grid && grid.explicit) {
    ctx.strokeStyle = grid.color;
    ctx.lineWidth = grid.width;
  } else {
    ctx.strokeStyle = isZero ? '#aaa' : grid?.color ?? '#e0e0e0';
    ctx.lineWidth = isZero ? 1 : grid?.width ?? 0.5;
  }
  const authoredDash = grid?.dash ?? [];
  const previousDash = authoredDash.length > 0 && ctx.getLineDash ? ctx.getLineDash() : [];
  if (authoredDash.length > 0) ctx.setLineDash(authoredDash);
  ctx.beginPath();
  ctx.moveTo(px0, gy);
  ctx.lineTo(px0 + pw, gy);
  ctx.stroke();
  if (authoredDash.length > 0) ctx.setLineDash(previousDash);
}


/** Resolve the value-axis MAJOR gridline stroke for `chart` at the current
 *  display scale. `explicit` is true when the file pinned any line property
 *  (color, width, or dash) under `<c:valAx><c:majorGridlines><c:spPr><a:ln>`;
 *  that flag tells
 *  `strokeValueGridlineH` to stroke every gridline in the resolved color
 *  uniformly (no `#aaa` zero-line emphasis), matching PowerPoint. With no
 *  explicit color the resolved `{ color: '#e0e0e0', width: 0.5 }` reproduces the
 *  historical faint hairline (byte-stable). */
export function valGridStroke(
  chart: ChartModel,
  ptToPx: number,
): { color: string; width: number; explicit: boolean; dash: number[] } {
  const { color, width } = resolveGridline(chart.valAxisGridlineColor, chart.valAxisGridlineWidthEmu, ptToPx);
  return {
    color,
    width,
    explicit: chart.valAxisGridlineColor != null
      || chart.valAxisGridlineWidthEmu != null
      || chart.valAxisGridlineDash != null,
    dash: dashPatternForPreset(chart.valAxisGridlineDash ?? undefined, width),
  };
}


export function valMinorGridStroke(
  chart: ChartModel,
  ptToPx: number,
): { color: string; width: number; explicit: boolean; dash: number[] } {
  const { color, width } = resolveGridline(
    chart.valAxisMinorGridlineColor,
    chart.valAxisMinorGridlineWidthEmu,
    ptToPx,
  );
  return {
    color,
    width,
    explicit: chart.valAxisMinorGridlineColor != null,
    dash: dashPatternForPreset(chart.valAxisMinorGridlineDash ?? undefined, width),
  };
}


export function secondaryMinorGridStroke(
  axis: SecondaryValueAxis,
  ptToPx: number,
): { color: string; width: number; explicit: boolean; dash: number[] } {
  const { color, width } = resolveGridline(
    axis.minorGridlineColor,
    axis.minorGridlineWidthEmu,
    ptToPx,
  );
  return {
    color,
    width,
    explicit: axis.minorGridlineColor != null
      || axis.minorGridlineWidthEmu != null
      || axis.minorGridlineDash != null,
    dash: dashPatternForPreset(axis.minorGridlineDash ?? undefined, width),
  };
}


export function secondaryMajorGridStroke(
  axis: SecondaryValueAxis,
  ptToPx: number,
): { color: string; width: number; explicit: boolean; dash: number[] } {
  const { color, width } = resolveGridline(
    axis.majorGridlineColor,
    axis.majorGridlineWidthEmu,
    ptToPx,
  );
  return {
    color,
    width,
    explicit: axis.majorGridlineColor != null
      || axis.majorGridlineWidthEmu != null
      || axis.majorGridlineDash != null,
    dash: dashPatternForPreset(axis.majorGridlineDash ?? undefined, width),
  };
}


/** Whether to draw CATEGORY-axis MAJOR gridlines (`<c:catAx><c:majorGridlines>`,
 *  ECMA-376 §21.2.2.100). Office omits them by default, so only `true` turns
 *  them on (null/undefined/false ⇒ off, byte-stable). */
export function drawCatMajorGridlines(chart: ChartModel): boolean {
  return chart.catAxisMajorGridlines === true;
}


/** Resolve the CATEGORY-axis major gridline stroke, mirroring
 *  {@link valGridStroke}. `<c:catAx><c:majorGridlines><c:spPr><a:ln>` gives the
 *  color/width (`chart.catAxisGridlineColor`/`catAxisGridlineWidthEmu`); absent
 *  ⇒ the same faint `#e0e0e0`/0.5 px default as the value axis. Category
 *  gridlines have no zero-line emphasis (there is no "zero category"), so a
 *  single resolved stroke suffices. */
export function catGridStroke(chart: ChartModel, ptToPx: number): { color: string; width: number; dash: number[] } {
  const stroke = resolveGridline(chart.catAxisGridlineColor, chart.catAxisGridlineWidthEmu, ptToPx);
  return {
    ...stroke,
    dash: dashPatternForPreset(chart.catAxisGridlineDash ?? undefined, stroke.width),
  };
}


export function catMinorGridStroke(chart: ChartModel, ptToPx: number): { color: string; width: number; dash: number[] } {
  const stroke = resolveGridline(
    chart.catAxisMinorGridlineColor,
    chart.catAxisMinorGridlineWidthEmu,
    ptToPx,
  );
  return {
    ...stroke,
    dash: dashPatternForPreset(chart.catAxisMinorGridlineDash ?? undefined, stroke.width),
  };
}


/** The plot-fraction positions (0..1 across the category extent) of the CATEGORY
 *  major gridlines. With crossBetween="between" (the bar/column default) they sit
 *  on the `count+1` band BOUNDARIES; under "midCat" at the `count` category
 *  CENTERS (§21.2.2.100/§21.2.2.32). They start where category 1 does: the slots
 *  of a backward trendline period have neither gridlines nor tick marks (PowerPoint
 *  control exports chart-2332-trend, -trend2 and -trend3).
 *  `horizontal`: the categories run upwards. */
export function catGridlineFractions(
  chart: ChartModel, slots: CategorySlots, horizontal = false, skip = 1,
): number[] {
  const onBoundary = isCrossBetween(chart);
  const { before, count } = slots;
  const fracs: number[] = [];
  if (count <= 0) return fracs;
  const last = onBoundary ? count : count - 1;
  const mirrored = catAxisReversed(chart) !== horizontal;
  for (let slot = before; slot <= last; slot += skip) {
    const fraction = last === 0 ? 0.5 : slot / last;
    fracs.push(mirrored ? 1 - fraction : fraction);
  }
  return fracs;
}

/** Major category tick marks: the gridline positions, less those skipped by
 * `c:tickMarkSkip`, which counts from category 1. A tick at the centre of a band
 * would run through its label (PowerPoint control exports, line and stock charts). */
export function catTickFractions(chart: ChartModel, slots: CategorySlots, horizontal = false): number[] {
  return catGridlineFractions(
    chart, slots, horizontal, Math.max(1, Math.floor(chart.catAxisTickMarkSkip ?? 1)),
  );
}


/** True when the value axis is reversed (`<c:valAx><c:scaling><c:orientation
 *  val="maxMin">`, ECMA-376 §21.2.2.130). Absent/"minMax" ⇒ false (byte-stable). */
export function valAxisReversed(chart: ChartModel): boolean {
  return chart.valAxisOrientation === 'maxMin';
}


/** True when the category axis is reversed (`<c:catAx>…orientation="maxMin">`). */
export function catAxisReversed(chart: ChartModel): boolean {
  return chart.catAxisOrientation === 'maxMin';
}


/** Build the shared calendar/category mapping for every classic chart family
 * that can be bound to `<c:dateAx>`. Keeping this in one place prevents combo,
 * line, area and stock renderers from assigning different x coordinates to
 * the same authored date cache. */
export function chartDateAxisPlan(
  chart: ChartModel,
  categories: readonly string[],
  reversed = catAxisReversed(chart),
  minLabelFraction: number | null = null,
): ReturnType<typeof planDateCategoryAxis> {
  if (chart.catAxisIsDate !== true) return null;
  const { before, after } = trendlineSlots(chart);
  return planDateCategoryAxis({
    unitsBefore: before,
    unitsAfter: after,
    categories,
    date1904: chart.date1904,
    baseTimeUnit: chart.catAxisBaseTimeUnit,
    majorTimeUnit: chart.catAxisMajorTimeUnit,
    majorUnit: chart.catAxisMajorUnit,
    minorTimeUnit: chart.catAxisMinorTimeUnit,
    minorUnit: chart.catAxisMinorUnit,
    explicitMin: chart.catAxisMin,
    explicitMax: chart.catAxisMax,
    crossBetween: isCrossBetween(chart),
    reversed,
    minLabelFraction,
    tickLabelSkip: chart.catAxisTickLabelSkip == null ? null : Math.max(1, Math.floor(chart.catAxisTickLabelSkip)),
    // Horizontal bars keep every label, also in PowerPoint.
    thinLabels: !authoredCatLabelRotation(chart) && !chart.chartType.endsWith('H'),
  });
}

/** Whether the series of a chart of clustered horizontal bars stand from the
 *  bottom up in each category, which its legend and data table list from the top
 *  down. They turn with reversed categories; stacked bars keep the file order
 *  (Word, PowerPoint and Excel exports, 2-D and 3-D). 3-D bars one behind
 *  another are not measured. */
export function clusteredBarsRunUp(chart: ChartModel): boolean {
  return chart.chartType === 'clusteredBarH' && chart.threeD?.barGrouping !== 'standard' && !catAxisReversed(chart);
}


/** Where the primary value axis of a category chart and its tick labels sit
 *  along the category axis, as fractions of the plot from its default edge
 *  (left; bottom for horizontal bars). 1 is the opposite edge, whose labels are
 *  painted, and reserve their band, outside it.
 *
 *  The value axis follows the category axis (§21.2.2.33 / §21.2.2.34, PowerPoint
 *  control exports): it crosses before the first category, after the last for
 *  `crosses="max"`, or at the one-based category `crossesAt`: on the boundary
 *  before it, or on its point with `crossBetween="midCat"`. Reversed categories
 *  mirror that position. Labels of an axis inside the plot are on its left, or
 *  on its right with reversed categories (`labelsFar`), while its ticks stay
 *  left; above a horizontal axis is inferred (no control).
 *
 *  `low` / `high` labels stay at the first / last category: inferred from the
 *  scatter controls, no category chart covers them.
 *
 *  A visible secondary value axis owns the opposite edge, so the primary one
 *  then keeps the default edge. On a date axis `crossesAt` is a serial: the axis
 *  crosses at the start of that day, or of its month on a month axis, within the
 *  dates (controls chart-2332-trend2 and -trend3). */
export function valueAxisPlacement(
  chart: ChartModel,
  categories: readonly string[],
): { axis: number; labels: number; labelsFar: boolean } {
  if (chart.valAxisHidden || chart.secondaryValAxis?.hidden === false) {
    return { axis: 0, labels: 0, labelsFar: false };
  }
  const at = chart.valAxisCrossesAt;
  const slots = categorySlots(chart, categories.length);
  // `autoZero` stands at the start of category 0, which a backward period of two
  // or more has in the plot; `min`, and `autoZero` on a date axis, keep the plot
  // edge (PowerPoint control exports chart-2332-trend and -trend2).
  const authored = at != null && Number.isFinite(at);
  const slot = authored ? at : slots.before > 0 ? 0 : 1;
  const dates = authored ? chartDateAxisPlan(chart, categories, false) : null;
  const crossing = !authored && chart.valAxisCrosses === 'max' ? 1
    : dates ? dates.startFraction(at!)
    : chart.catAxisIsDate === true || (!authored && chart.valAxisCrosses === 'min') ? 0
      : clamp((slots.before + slot - 1) / Math.max(1, isCrossBetween(chart) ? slots.count : slots.count - 1), 0, 1);
  const reversed = catAxisReversed(chart);
  const axis = reversed ? 1 - crossing : crossing;
  const labels = chart.valAxisTickLabelPos === 'low' ? (reversed ? 1 : 0)
    : chart.valAxisTickLabelPos === 'high' ? (reversed ? 0 : 1) : axis;
  // An authored date after the last one leaves the labels beside the axis inside
  // the plot (chart-2332-trend3). Inferred: for `midCat` and horizontal bars, and
  // that reversed dates keep theirs outside.
  const far = labels === 1 && !(dates && chart.valAxisTickLabelPos !== 'high');
  return { axis, labels, labelsFar: far || (labels > 0 && reversed) };
}


/** Widen the insets of an outer layout `w` px wide for turned labels. */
export function fitTurnedLabelInsets(inset: ChartPad, hangs: readonly TurnedLabelHang[], w: number): void {
  inset.l = Math.max(inset.l, turnedLabelSpacePx(hangs, 0, w - inset.r, 0));
  inset.r = Math.max(inset.r, turnedLabelSpacePx(hangs, 1, w - inset.l, 0));
}


/** Move the measured outer-layout insets with the bands of axes whose labels
 *  sit at the opposite edge. The category title keeps the bottom edge. */
export function moveOuterAxisInsets(
  inset: ChartPad, valueRight: boolean, categoryTop: boolean, catTitleBandH: number,
): void {
  if (valueRight) [inset.l, inset.r] = [inset.r, inset.l];
  if (categoryTop) {
    inset.t += inset.b - catTitleBandH;
    inset.b = catTitleBandH;
  }
}


/** A deleted value axis (`<c:delete val="1"/>`, §21.2.2.40) keeps its gridlines:
 * Excel draws those that its axis states, without the labels, ticks and rule. */
export function valueGridOrAxisVisible(chart: ChartModel): boolean {
  return !chart.valAxisHidden
    || chart.valAxisMajorGridlines === true || chart.valAxisMinorGridlines === true;
}

/** Whether to draw value-axis MAJOR gridlines. Office writes `<c:majorGridlines>`
 *  on the value axis by default, so the historical always-on behavior maps to
 *  "draw unless the model explicitly says the element is absent". `undefined`
 *  (parser didn't model it) ⇒ true (byte-stable); `false` (axis present without
 *  the element) ⇒ off. */
export function drawValMajorGridlines(chart: ChartModel): boolean {
  return chart.valAxisMajorGridlines !== false;
}


/** A resolved value-axis plan: rounded bounds, the major gridline VALUES to
 *  stroke, an optional minor gridline VALUES list, and the value→fraction map
 *  (0 at the axis min end, 1 at the max end — before any pixel flip). Centralizes
 *  the CH6 major unit / logBase / orientation handling so every value-axis
 *  family shares one spec-faithful code path. With no CH6 fields set the plan is
 *  byte-identical to the old inline math: `step`/bounds from `valueAxisScale`,
 *  `majorLines = [min, min+step, … max]`, `frac(v) = (v-min)/(max-min)`. */
export interface ValueAxisPlan {
  min: number;
  max: number;
  step: number;
  majorLines: number[];
  minorLines: number[];
  minorTicks: number[];
  /** 0..1 position of `v` from the axis minimum toward the maximum (log-aware,
   *  orientation-aware). Renderers turn this into a pixel with
   *  `plotBottom - frac(v) * plotHeight` (vertical) — the reversal is already
   *  baked in, so callers keep their existing `- frac*len` form. */
  frac: (v: number) => number;
}


/** Convert an OOXML percent-axis value (stored as a 0..1 ratio) into the
 * renderer's percentStacked geometry space (0..100 percentage points). */
export function valueAxisUnitInRendererSpace(
  value: number | null | undefined,
  percentStacked: boolean,
): number | null | undefined {
  return value == null || !percentStacked ? value : value * 100;
}


/** Number format of a percent-stacked value axis, whose ticks are ratios. The
 * parser reports no code for `General`, linked or not. PowerPoint control
 * export: an authored `General` with sourceLinked="0" shows 0 to 1. Linked
 * (the default when omitted) or without `c:numFmt` the axis reads 0%. */
export function percentAxisFormatCode(
  code: string | null | undefined,
  authored: ChartAxisNumberFormat | null | undefined,
): string {
  return code ?? (authored?.authoredCode === 'General' && authored.sourceLinked === false ? 'General' : '0%');
}


/** Format a primary value-axis tick from the renderer's data space. For a
 * percentStacked chart the plotted values are percentage points, while the
 * axis numFmt still expects the OOXML ratio (0.5 → 50%). */
export function formatPrimaryValueAxisTick(
  chart: ChartModel,
  value: number,
  percentStacked: boolean,
): string {
  return formatChartValWithCode(
    (percentStacked ? value / 100 : value) / displayUnitDivisor(chart.valAxisDisplayUnits),
    percentStacked
      ? percentAxisFormatCode(chart.valAxisFormatCode, chart.valAxisNumberFormat) : chart.valAxisFormatCode,
    chart.date1904,
    chartFormatSections(chart, 'valAxisFormat'),
    chart.regionalFormat,
  );
}


export function displayUnitDivisor(units: ChartDisplayUnits | null | undefined): number {
  const divisor = units?.divisor;
  return divisor != null && Number.isFinite(divisor) && divisor > 0 ? divisor : 1;
}


export function formatAxisTickWithUnits(
  value: number,
  formatCode: string | null | undefined,
  date1904: boolean | undefined,
  units: ChartDisplayUnits | null | undefined,
  /** Section metadata for `formatCode` ({@link formatChartValWithCode}). */
  formatSections?: ChartFormatSections,
  regionalFormat?: string,
): string {
  return formatChartValWithCode(value / displayUnitDivisor(units), formatCode, date1904, formatSections, regionalFormat);
}


function automaticDisplayUnitLabel(units: ChartDisplayUnits, regionalFormat?: string): string {
  const names: Record<string, string> = {
    hundreds: 'Hundreds',
    thousands: 'Thousands',
    tenThousands: 'Ten Thousands',
    hundredThousands: 'Hundred Thousands',
    millions: 'Millions',
    tenMillions: 'Ten Millions',
    hundredMillions: 'Hundred Millions',
    billions: 'Billions',
    trillions: 'Trillions',
  };
  return units.builtInUnit ? (names[units.builtInUnit] ?? units.builtInUnit) : formatChartVal(units.divisor, regionalFormat);
}


/** Paint the optional §21.2.2.46 display-unit labels after the family painter.
 * Their manual layout is chart-space (not plot-space), so this shared overlay
 * avoids a separate approximation in every chart family. */
export function drawChartDisplayUnitLabels(
  ctx: CanvasRenderingContext2D,
  chart: ChartModel,
  rect: ChartRect,
  ptToPx: number,
): void {
  // Fallback anchors (fractions of the chart rect) for a label without an
  // authored manual layout: library policy. §21.2.2.46 dispUnitsLbl defines no
  // default position and no Office measurement is recorded (#1259).
  // The label stays beside value-axis labels at the right of the plot.
  const valueRight = /^(clusteredBar|stackedBar(Pct)?|(stacked)?(Line|line|Area|area)(Pct)?)$/.test(chart.chartType)
    && chart.threeD == null && valueAxisPlacement(chart, chart.categories).labels === 1;
  const entries = [
    { units: chart.valAxisDisplayUnits, vertical: true, fallbackX: rect.x + rect.w * (valueRight ? 0.92 : 0.08), fallbackY: rect.y + rect.h * 0.12, axis: { size: chart.valAxisFontSizeHpt, bold: chart.valAxisFontBold, italic: chart.valAxisFontItalic, color: chart.valAxisFontColor, paintAuthored: chart.valAxisFontPaintAuthored, face: chart.valAxisFontFace } },
    { units: chart.catAxisDisplayUnits, vertical: false, fallbackX: rect.x + rect.w * 0.82, fallbackY: rect.y + rect.h * 0.82, axis: { size: chart.catAxisFontSizeHpt, bold: chart.catAxisFontBold, italic: chart.catAxisFontItalic, color: chart.catAxisFontColor, paintAuthored: chart.catAxisFontPaintAuthored, face: chart.catAxisFontFace } },
    { units: chart.secondaryValAxis?.displayUnits, vertical: true, fallbackX: rect.x + rect.w * 0.92, fallbackY: rect.y + rect.h * 0.12, axis: { size: chart.secondaryValAxis?.fontSizeHpt, bold: chart.secondaryValAxis?.fontBold, italic: chart.secondaryValAxis?.fontItalic, color: chart.secondaryValAxis?.fontColor, paintAuthored: chart.secondaryValAxis?.fontPaintAuthored, face: chart.secondaryValAxis?.fontFace } },
    { units: chart.secondaryCatAxis?.displayUnits, vertical: false, fallbackX: rect.x + rect.w * 0.82, fallbackY: rect.y + rect.h * 0.08, axis: { size: chart.secondaryCatAxis?.fontSizeHpt, bold: chart.secondaryCatAxis?.fontBold, italic: chart.secondaryCatAxis?.fontItalic, color: chart.secondaryCatAxis?.fontColor, paintAuthored: chart.secondaryCatAxis?.fontPaintAuthored, face: chart.secondaryCatAxis?.fontFace } },
  ];
  for (const { units, vertical, fallbackX, fallbackY, axis } of entries) {
    const label = units?.label;
    if (!units || !label) continue;
    const text = label.text ?? automaticDisplayUnitLabel(units, chart.regionalFormat);
    const chartText = chart.chartTextStyle;
    const fontPx = chartTextFontSizePx(
      label.fontSizeHpt ?? axis.size ?? chartText?.fontSizeHpt,
      ptToPx,
    ) ?? 10 * ptToPx;
    const fontBold = label.fontBold ?? axis.bold ?? chartText?.fontBold ?? false;
    const fontItalic = label.fontItalic ?? axis.italic ?? chartText?.fontItalic ?? false;
    const fontPaint = label.fontPaintAuthored === true
      ? { color: label.fontColor, hidden: label.fontHidden === true || label.fontColor == null }
      : axis.paintAuthored === true
        ? { color: axis.color, hidden: axis.color == null }
        : chartText?.fontPaintAuthored === true
          ? { color: chartText.fontColor, hidden: chartText.fontColor == null }
          : { color: label.fontColor ?? axis.color ?? chartText?.fontColor, hidden: false };
    if (fontPaint.hidden) continue;
    const fontColor = fontPaint.color;
    const fontFace = label.fontFace ?? axis.face ?? chartText?.fontFace;
    ctx.save();
    ctx.font = chartFontCss(
      fontPx,
      chartFontFamily(chart, fontFace, 'minor'),
      fontBold,
      fontItalic,
    );
    const rotation = label.rotation != null
      ? (label.rotation / 60_000) * Math.PI / 180
      : vertical ? -Math.PI / 2 : 0;
    // Authored breaks stack lines; the box covers the whole line block.
    const textWidth = measureAuthoredTextWidth(ctx, text);
    const lineHeight = axisLabelLineHeightPx(fontPx);
    const textHeight = fontPx + authoredExtraLinesHeight([text], lineHeight);
    const rotatedW = Math.abs(Math.cos(rotation)) * textWidth + Math.abs(Math.sin(rotation)) * textHeight;
    const rotatedH = Math.abs(Math.sin(rotation)) * textWidth + Math.abs(Math.cos(rotation)) * textHeight;
    const automatic = {
      x: fallbackX - rotatedW / 2,
      y: fallbackY - rotatedH / 2,
      w: rotatedW,
      h: rotatedH,
    };
    const positioned = label.manualLayout
      ? resolveManualLayoutRect(
          { ...label.manualLayout, w: undefined, h: undefined },
          rect,
          automatic,
        )
      : automatic;
    if (!positioned) { ctx.restore(); continue; }
    const cx = positioned.x + positioned.w / 2;
    const cy = positioned.y + positioned.h / 2;
    paintChartLabelBox(
      ctx,
      effectiveLinkedLabelBox(
        chart,
        label.boxStyle,
        chart.chartStyleRoles?.axisTitle,
        rawLinkedChartStyleRole(chart, 'axisTitle'),
        true,
      ),
      positioned,
      ptToPx,
    );
    ctx.translate(cx, cy);
    if (rotation !== 0) ctx.rotate(rotation);
    ctx.fillStyle = fontColor ? `#${fontColor}` : '#595959';
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    fillAuthoredText(ctx, text, 0, 0, lineHeight);
    ctx.restore();
  }
}


/** Grow the `[min, max]` pair of a data range by one value. */
export function widenExtent(extent: [number, number], value: number): void {
  extent[0] = Math.min(extent[0], value);
  extent[1] = Math.max(extent[1], value);
}


/** Whether a plotted value counts for the automatic range of its axis: zero and
 *  below have no place on a logarithmic one. No control covers a logarithmic
 *  percentStacked axis; it keeps every value. */
export function hasPlaceOnAxis(
  value: number, logBase: number | null | undefined, percentStacked: boolean,
): boolean {
  return value > 0 || percentStacked || !((logBase ?? 0) >= 2);
}


/**
 * Where an automatic value axis starts when it does not start at zero: half of
 * the range of the values below the smallest one, rounded down to the major
 * unit. It starts at zero when the largest value is more than 1.2 times the
 * smallest. ECMA-376 leaves an omitted `<c:min>` (§21.2.2.107) to the
 * application. Word does this for column, horizontal bar, line, area, stacked
 * and stock charts (57 PDFs); Excel and PowerPoint do the same in the charts
 * compared. A scatter chart goes 5 % below.
 */
export const OFFSET_AXIS_PADDING = 0.5;

/** Build a {@link ValueAxisPlan} for the primary value axis. `dataMin`/`dataMax`
 *  are the raw data extents already massaged by the caller (0-anchoring, pct
 *  normalization, explicit valMin/valMax). `axisLenPt` drives the auto major
 *  unit. Reversal is read from the chart's value-axis orientation.
 *  `percentExtent` covers what a percentStacked chart draws beyond its stacks. */
export function planValueAxis(
  chart: ChartModel,
  dataMin: number,
  dataMax: number,
  axisLenPt?: number,
  percentStacked = false,
  axisOrientation: 'vertical' | 'horizontal' = 'vertical',
  percentExtent: readonly [number, number] = [0, 0],
  labelLinePt?: number | HorizontalTickLabels,
): ValueAxisPlan {
  const reversed = valAxisReversed(chart);
  const logBase = chart.valAxisLogBase;
  const isLog = logBase != null && isFinite(logBase) && logBase >= 2;
  // A smoothed percentStacked line can leave the normalized extent (see
  // smoothCurveExtent). Excel 365 then takes the automatic percent unit from
  // the widened range and snaps the bound outward to it: a curve dipping to
  // -2% gives -20%..100%, one peaking at 106% gives 0%..120%. Error bars do the
  // same: -25% to 175% gives -50%..200% (PowerPoint control exports of lines,
  // areas and columns). Only an extent crossing the normalized bound (below 0 /
  // above 100, or past a negative stack) widens it; otherwise the plan is
  // unchanged. An authored bound (`c:scaling` `c:min` / `c:max`) fixes its
  // side: the extent never widens it, and neither the snap nor the automatic
  // unit reads the extent beyond it. A share plus an error amount can miss 100
  // by a few ulps, which must not add a unit.
  const [extentLow, extentHigh] = percentExtent.map(value => Math.round(value * 1e6) / 1e6);
  const snapLow = percentStacked && chart.valMin == null && extentLow < Math.min(dataMin, 0);
  const snapHigh = percentStacked && chart.valMax == null && extentHigh > Math.max(dataMax, 0);
  const percentMin = snapLow ? extentLow : dataMin;
  const percentMax = snapHigh ? extentHigh : dataMax;
  const authoredMajorUnit = valueAxisUnitInRendererSpace(
    chart.valAxisMajorUnit,
    percentStacked,
  );
  const majorUnit = percentStacked
    && !isLog
    && !(authoredMajorUnit != null && isFinite(authoredMajorUnit) && authoredMajorUnit > 0)
      ? automaticPercentMajorUnit(percentMin, percentMax, axisOrientation, axisLenPt, labelLinePt)
      : authoredMajorUnit;
  const snapUnit = majorUnit != null && isFinite(majorUnit) && majorUnit > 0 && !isLog
    ? majorUnit : null;
  const percentLow = snapLow && snapUnit != null
    ? Math.floor(percentMin / snapUnit) * snapUnit : dataMin;
  const percentHigh = snapHigh && snapUnit != null
    ? Math.ceil(percentMax / snapUnit) * snapUnit : dataMax;
  // c:valAx values remain ratios for percentStacked charts, but all plotted
  // geometry in this renderer is expressed as percentage points. Explicit
  // bounds/units therefore cross the same ×100 boundary as the series values.
  // With no explicit bounds, percentStacked uses its exact normalized extent
  // (0..100 or -100..100) instead of adding ordinary numeric-axis headroom.
  const explicitMin = valueAxisUnitInRendererSpace(chart.valMin, percentStacked)
    ?? (percentStacked ? percentLow : chart.valMin);
  const explicitMax = valueAxisUnitInRendererSpace(chart.valMax, percentStacked)
    ?? (percentStacked ? percentHigh : chart.valMax);
  const needsMinorTicks = chart.valAxisMinorTickMark != null
    && chart.valAxisMinorTickMark !== 'none';
  const mu = valueAxisUnitInRendererSpace(chart.valAxisMinorUnit, percentStacked);
  const numeric = planNumericValueAxis({
    dataMin: percentLow,
    dataMax: percentHigh,
    explicitMin,
    explicitMax,
    axisLenPt,
    axisOrientation,
    labelLinePt,
    ...(chartModelIsChartEx(chart) || /^surface/.test(chart.chartType)
      ? { independentEnds: true } : { offsetPadding: OFFSET_AXIS_PADDING }),
    majorUnit,
    minorUnit: mu,
    needMinor: chart.valAxisMinorGridlines === true || needsMinorTicks,
    logBase,
    reversed,
  });
  const { min, max, majorUnit: step, majorTicks: majorLines } = numeric;
  const minorLines = chart.valAxisMinorGridlines ? numeric.minorTicks : [];
  return {
    min, max, step, majorLines, minorLines, minorTicks: numeric.minorTicks,
    frac: numeric.fraction,
  };
}


/** Resolve an axis label font size (px) from <c:txPr> hpt or a proportional
 *  fallback. ptToPx comes from the host renderer (EMU/px scale at display). */
export function axisLabelPx(sizeHpt: number | null | undefined, h: number, ptToPx: number): number {
  return chartTextFontSizePx(sizeHpt, ptToPx) ?? Math.max(8, h * 0.045);
}

/** Overflow fallback for the measured tick-label text widths of the vertical
 *  value axes beside the plot (primary and secondary). Callers lay out with
 *  the full measured widths first and call this only when that layout leaves
 *  no plot (width <= 0), so every chart that fits, automatic or authored,
 *  keeps its exact geometry. `roomW` is the plot width the same layout has
 *  with no label text: the width the labels and the plot share.
 *
 *  Library policy: ECMA-376 defines no automatic plot-area geometry (see
 *  ChartPad in layout.ts). Without a fallback, a long number format (literal
 *  text in `formatCode`) made the reserved bands wider than the chart, and the
 *  painter drew nothing but the background. The label texts then keep at
 *  most half of `roomW`, so the plot gets the other half, as the horizontal
 *  bar category band already does in families/bar.ts. Only the widest bands
 *  are narrowed, to one common width that spends that budget exactly (a short
 *  axis keeps its complete labels beside a long one), and the painter elides
 *  each label to its fitted width. */
export function fitValueLabelWidths(widths: readonly number[], roomW: number): number[] {
  let budget = Math.max(0, roomW) / 2;
  if (widths.reduce((sum, width) => sum + width, 0) <= budget) return [...widths];
  // Water-fill: settle the narrow bands in ascending order while each still
  // fits an equal share of the remaining budget; the rest share the cap.
  const order = widths.map((_, index) => index).sort((a, b) => widths[a] - widths[b]);
  let cap = 0;
  for (let k = 0; k < order.length; k++) {
    const share = budget / (order.length - k);
    if (widths[order[k]] > share) { cap = share; break; }
    budget -= widths[order[k]];
  }
  return widths.map(width => Math.min(width, cap));
}


/** Frame of a plot between the measured tick labels of the vertical value axes,
 *  `[primary, secondary]` wide. {@link fitValueLabelWidths} narrows them where
 *  they leave no plot, or where the primary labels are wider than it. `bounded`
 *  leaves out the second case: the plot has an authored width. */
export function frameBetweenLabels(
  widths: readonly [number, number], bounded: boolean, frameFor: (valueW: number, secondaryW: number) => ChartFrame,
): { frame: ChartFrame; valLabelW: number; secLabelW: number; valLabelMaxW?: number; secLabelMaxW?: number } {
  const [valueW, secondaryW] = widths;
  const frame = frameFor(valueW, secondaryW);
  const { pw } = frame.plotRect;
  if (valueW + secondaryW <= 0 || (pw > 0 && (bounded || valueW <= pw))) {
    return { frame, valLabelW: valueW, secLabelW: secondaryW };
  }
  const [valLabelW, secLabelW] = fitValueLabelWidths(widths, frameFor(0, 0).plotRect.pw);
  return {
    frame: frameFor(valLabelW, secLabelW), valLabelW, secLabelW,
    valLabelMaxW: valLabelW < valueW ? valLabelW : undefined,
    secLabelMaxW: secLabelW < secondaryW ? secLabelW : undefined,
  };
}


/** Wrap text against the active canvas font without discarding characters.
 * Authored line breaks (e.g. a category cell "FY2024\n1Q") always start a new
 * line, as PowerPoint and Excel draw them; within each line, words are kept
 * intact when possible and a single over-wide token is split at measured
 * character boundaries. Leading and trailing breaks are trimmed like other
 * outer whitespace. Used by chart families whose category-label band is an
 * input to plot layout. */
export function wrapMeasuredText(
  ctx: CanvasRenderingContext2D,
  text: string | ChartLabelText,
  maxWidth: number,
  singleTokenOverhangPx = 0,
): string[] {
  const held = typeof text === 'string' ? null : heldSpaces(text);
  if (held) {
    return heldParagraphs((text as ChartLabelText).text, held).flatMap(words =>
      wrapMeasuredWords(ctx, words, maxWidth, singleTokenOverhangPx));
  }
  const source = typeof text === 'string' ? text : text.text;
  const paragraphs = source.trim().split(/\r\n|\r|\n/);
  if (paragraphs.length === 1) return wrapMeasuredLine(ctx, paragraphs[0], maxWidth, singleTokenOverhangPx);
  return paragraphs.flatMap(paragraph => wrapMeasuredLine(ctx, paragraph, maxWidth, singleTokenOverhangPx));
}

/** Lines of a label in at most `maxWidth`. One that fits keeps its text as it is. */
export function wrapFittedLabel(
  ctx: CanvasRenderingContext2D, label: string | ChartLabelText, maxWidth: number,
): string[] {
  const text = typeof label === 'string' ? label : label.text;
  return measureAuthoredTextWidth(ctx, text) <= maxWidth
    ? authoredTextLines(text) : wrapMeasuredText(ctx, label, maxWidth);
}

/** The first `count` lines. Office ends the last line that has room with an
 *  ellipsis, after a whole word where the line has one. */
export function cutLabelLines(
  ctx: CanvasRenderingContext2D, lines: string[], count: number, maxWidth: number,
): string[] {
  if (lines.length <= count) return lines;
  let last = lines[count - 1].trimEnd();
  while (/\s/.test(last) && ctx.measureText(`${last}\u2026`).width > maxWidth) last = last.replace(/\s+\S*$/, '');
  return [...lines.slice(0, count - 1), elideToWidth(ctx, `${last}\u2026`, maxWidth)];
}

// A grouped number must not wrap inside itself. Some locales group with a
// space (fr-FR U+202F, others U+00A0), which the whitespace split would break
// at and rewrite as U+0020. Only separators the number formatter generated
// are held, and their positions arrive beside the text
// (`ChartLabelText.heldBreaks`): a plain string, whatever it contains, wraps
// exactly as it always did, and so does a label whose generated separators
// are not spaces (en-US `,`). Holding applies to word splitting only: a
// token too wide for the line is split by measured code-point prefixes as
// always, at a held separator like at any other character.

/** The held positions of `label` that are spaces, or null when there are none
 * (nothing differs from wrapping the plain text). */
function heldSpaces(label: ChartLabelText): ReadonlySet<number> | null {
  let spaces: Set<number> | null = null;
  for (const at of label.heldBreaks) {
    if (/\s/.test(label.text[at] ?? '')) (spaces ??= new Set()).add(at);
  }
  return spaces;
}

/** The words of `label` between which a line may break. */
export function labelWords(label: ChartLabelText): string[] {
  const held = heldSpaces(label);
  return held ? heldParagraphs(label.text, held).flat() : label.text.split(/\s+/);
}

/** The words of each paragraph of `source` as the plain path finds them
 * (outer whitespace trimmed, authored breaks, runs of spaces), except that a
 * held position is not whitespace. */
function heldParagraphs(source: string, held: ReadonlySet<number>): string[][] {
  const isSpace = (at: number): boolean => !held.has(at) && /\s/.test(source[at]);
  let start = 0;
  let end = source.length;
  while (start < end && isSpace(start)) start++;
  while (end > start && isSpace(end - 1)) end--;
  const paragraphs: string[][] = [[]];
  let word = '';
  const endWord = (): void => {
    if (word) paragraphs[paragraphs.length - 1].push(word);
    word = '';
  };
  for (let at = start; at < end; at++) {
    const char = source[at];
    if (!isSpace(at)) {
      word += char;
      continue;
    }
    endWord();
    if (char === '\r' || char === '\n') {
      if (char === '\r' && source[at + 1] === '\n') at++;
      paragraphs.push([]);
    }
  }
  endWord();
  return paragraphs;
}

function wrapMeasuredLine(
  ctx: CanvasRenderingContext2D,
  text: string,
  maxWidth: number,
  singleTokenOverhangPx: number,
): string[] {
  return wrapMeasuredWords(ctx, text.trim().split(/\s+/).filter(Boolean), maxWidth, singleTokenOverhangPx);
}

function wrapMeasuredWords(
  ctx: CanvasRenderingContext2D,
  words: readonly string[],
  maxWidth: number,
  singleTokenOverhangPx: number,
): string[] {
  if (words.length === 0) return [''];
  const lines: string[] = [];
  let line = '';
  const pushToken = (token: string): void => {
    const trial = line ? `${line} ${token}` : token;
    if (ctx.measureText(trial).width <= maxWidth) {
      line = trial;
      return;
    }
    if (line) {
      lines.push(line);
      line = '';
    }
    if (ctx.measureText(token).width <= maxWidth + singleTokenOverhangPx) {
      line = token;
      return;
    }
    // Find each largest fitting code-point prefix by binary search, in twice the
    // length of the line before. Measuring every growing prefix, or searching the
    // whole rest for each line, makes a single long unbroken label quadratic.
    const chars = Array.from(token);
    const fits = (from: number, to: number): boolean => ctx.measureText(chars.slice(from, to).join('')).width <= maxWidth;
    let start = 0;
    let reach = 32;
    while (start < chars.length) {
      while (start + reach < chars.length && fits(start, start + reach)) reach *= 2;
      let low = start + 1;
      let high = Math.min(chars.length, start + reach);
      let end = start + 1; // Always make progress, even if one glyph is wider.
      while (low <= high) {
        const mid = Math.floor((low + high) / 2);
        if (fits(start, mid)) {
          end = mid;
          low = mid + 1;
        } else {
          high = mid - 1;
        }
      }
      const chunk = chars.slice(start, end).join('');
      reach = Math.max(2, 2 * (end - start));
      start = end;
      if (start < chars.length) lines.push(chunk);
      else line = chunk;
    }
  };
  for (const word of words) pushToken(word);
  if (line) lines.push(line);
  return lines.length ? lines : [''];
}


/** Whether the CATEGORY tick labels should be drawn. `<c:catAx><c:tickLblPos
 *  val="none">` (ECMA-376 §21.2.2.207) hides them; anything else (incl. absent)
 *  shows them, so the default is byte-stable. */
export function catLabelsVisible(chart: ChartModel): boolean {
  return chart.catAxisTickLabelPos !== 'none';
}


/** 90° in 60000ths of a degree. `ST_FixedAngle` (ECMA-376 §20.1.10.23) bounds
 *  a fixed-range angle to the OPEN interval "greater than -5400000 / less than
 *  5400000", so ±5400000 itself lies outside the schema type — but Office's
 *  Format-Axis "Custom angle" control accepts -90°…+90° INCLUSIVE, so the code
 *  below deliberately uses a closed boundary (`> LIMIT` rejects, `== LIMIT`
 *  honors) to keep genuine ±90° (vertical) axis labels working. */
const FIXED_ANGLE_LIMIT_60K = 5_400_000;


/** Category-axis label rotation in RADIANS (canvas convention), from
 *  `<c:catAx|dateAx><c:txPr><a:bodyPr rot>` (DrawingML `ST_Angle`
 *  §20.1.10.3, 60000ths of a degree). Returns 0 when unset — the un-rotated
 *  fast path callers keep.
 *
 *  `bodyPr@rot` is typed `ST_Angle` (a restriction of XML Schema `int`, so any
 *  integer is schema-valid), but a *text* rotation is only meaningful within
 *  the `ST_FixedAngle` (§20.1.10.23) fixed-angle domain — an open interval
 *  (-90°, 90°) at the schema level, which Office's Format-Axis "Custom angle"
 *  control widens to -90°…+90° inclusive (we follow the UI's closed range; see
 *  {@link FIXED_ANGLE_LIMIT_60K}). Office writes `rot="-60000000"` (-1000°,
 *  ≈2.8 full turns) as a sentinel for "auto / horizontal" axis text and renders
 *  those labels horizontal; the identical value even appears on the numeric
 *  value axes whose Office-rendered labels are horizontal. So a rot whose magnitude exceeds ±90°
 *  is outside the valid text-rotation domain and is treated as no rotation
 *  (0°) rather than reduced mod 360 (which would map -1000° → +80°,
 *  near-vertical). Genuine rotations within the
 *  closed range (-45° = -2700000, -90° = -5400000) are honored unchanged. */
export function catLabelRotationRad(chart: ChartModel): number {
  return authoredCatLabelRotation(chart) ? (chart.catAxisLabelRotation! / 60000) * (Math.PI / 180) : 0;
}

/** Whether the labels keep an authored angle, 0 included. */
export function authoredCatLabelRotation({ catAxisLabelRotation: rot }: ChartModel): boolean {
  return rot != null && Math.abs(rot) <= FIXED_ANGLE_LIMIT_60K;
}


/** Whether a turned label has its start at the tick mark, not its end. Labels
 *  hang away from the plot, so a clockwise label below the axis starts at its
 *  tick mark and one above the axis ends there; the other direction is the
 *  mirror image (PowerPoint control chart-2332-turned). */
export function turnedLabelStartsAtTick(rotRad: number, above: boolean): boolean {
  return rotRad > 0 !== above;
}

/** From the nearest corner of a turned label to the middle of its text at the tick
 *  mark, measured away from the axis. */
export function turnedLabelRisePx(text: string, rotRad: number, fontPx: number): number {
  return Math.cos(rotRad) * axisLabelLineHeightPx(fontPx) * authoredTextLines(text).length / 2;
}

/** Draw a category label at `(x, y)` with optional rotation. `rotRad === 0`
 *  keeps the exact non-rotated draw the callers used before (byte-stable):
 *  `ctx.fillText(text, x, y)` with the caller's current align/baseline. When
 *  rotated, the label pivots around `(x, y)`, see {@link turnedLabelStartsAtTick}. */
export function drawRotatedCatLabel(
  ctx: CanvasRenderingContext2D, text: string, x: number, y: number, rotRad: number,
  // Authored line breaks start new lines this far apart. Unrotated lines grow
  // with the caller's baseline; rotated lines stack perpendicular to the text
  // direction, centred as a block on the pivot.
  lineHeightPx: number,
  // Optional per-line elision budget.
  maxWidthPx?: number,
  above = false,
): void {
  if (rotRad === 0) {
    fillAuthoredText(ctx, text, x, y, lineHeightPx, maxWidthPx);
    return;
  }
  ctx.save();
  ctx.translate(x, y);
  ctx.rotate(rotRad);
  ctx.textAlign = turnedLabelStartsAtTick(rotRad, above) ? 'left' : 'right';
  ctx.textBaseline = 'middle';
  fillAuthoredText(ctx, text, 0, 0, lineHeightPx, maxWidthPx);
  ctx.restore();
}

/** Draw a tick label below (or above) a horizontal axis at `ruleY`. With a `box`
 *  its font box stands `gapPx` from the rule. Authored lines grow away from the
 *  axis. The nearest corner of a rotated label stands at this distance. */
export function drawCategoryTickLabel(
  ctx: CanvasRenderingContext2D, text: string, x: number, ruleY: number, gapPx: number, above: boolean,
  rotRad: number, box: TextLineBox | undefined, fontPx: number, maxWidthPx?: number,
): void {
  const lineH = axisLabelLineHeightPx(fontPx);
  if (rotRad !== 0) {
    drawRotatedCatLabel(ctx, text, x, ruleY + (above ? -1 : 1) * (gapPx + turnedLabelRisePx(text, rotRad, fontPx)), rotRad, lineH, maxWidthPx, above);
    return;
  }
  const y = horizontalTickLabelY(ctx, box, fontPx, ruleY, gapPx, above);
  (above ? fillAuthoredText : fillAuthoredTextDownward)(ctx, text, x, y, lineH, maxWidthPx);
}

/**
 * Centre of an axis title with a CT_Title manual layout. Its x/y name the corner
 * of the title's turned frame ({@link titleFrameRect}), which Office fits to the
 * text (w/h are ignored) and keeps inside the chart. Measured in PDFs of Excel:
 * 8 pt titles, level and turned, of one and two lines.
 */
export function manualAxisTitleCentre(
  layout: ChartManualLayout, chartRect: ChartRect, anchor: { x: number; y: number },
  text: ChartRect, rotation: number, fontPx: number, ptToPx: number,
): { x: number; y: number } {
  const frame = titleFrameRect(text, fontPx, ptToPx);
  const cos = Math.abs(Math.cos(rotation));
  const sin = Math.abs(Math.sin(rotation));
  const w = frame.w * cos + frame.h * sin;
  const h = frame.w * sin + frame.h * cos;
  const resolved = resolveManualLayoutRect(
    { ...layout, w: undefined, h: undefined }, chartRect, { x: anchor.x - w / 2, y: anchor.y - h / 2, w, h },
  );
  if (!resolved) return anchor;
  const inside = (start: number, size: number, from: number, room: number): number =>
    Math.max(from, Math.min(start, from + room - size)) + size / 2;
  return {
    x: inside(resolved.x, w, chartRect.x, chartRect.w),
    y: inside(resolved.y, h, chartRect.y, chartRect.h),
  };
}

/** Draw an axis title at an explicit anchor in the outer gutter band. The
 *  side-based compatibility rotation is resolved in one place, with authored
 *  DrawingML body orientation remaining authoritative. */
export function drawAxisTitle(
  ctx: CanvasRenderingContext2D,
  text: string,
  anchorX: number, anchorY: number,
  side: ChartAxisTitleSide,
  fontSizePx: number,
  bold: boolean,
  italic: boolean,
  color: string,
  // Length of the plot along the axis (width for the bottom cat title, height
  // for the rotated val title), centred on the anchor.
  plotPx: number,
  // Resolved CSS font-family (element face ?? theme heading ?? sans-serif).
  fontFamily = 'sans-serif',
  authoredRotation?: number | null,
  authoredVerticalMode?: ChartModel['catAxisTitleVerticalMode'],
  manualLayout?: ChartManualLayout | null,
  chartRect?: ChartRect,
  box?: ChartLabelBox | null,
  ptToPx = 1,
  // Classic 2-D charts: `text` went through `withWrappedAxisTitles`. Titles of
  // ChartEx charts are elided at the ends of the plot instead.
  wrapped = false,
): void {
  ctx.save();
  ctx.font = chartFontCss(fontSizePx, fontFamily, bold, italic);
  ctx.fillStyle = color;
  // Every line, authored or wrapped, stands one line below the previous one,
  // stacked perpendicular to the text and centred on the anchor. An authored
  // title layout is authoritative and is never elided.
  const label = manualLayout || wrapped
    ? text : authoredTextLines(text).map(line => elideToWidth(ctx, line, plotPx)).join('\n');
  const linePx = wrapped && authoredLineCount(label) > 1 ? axisTitleLinePx(ctx, ctx.font, fontSizePx) : fontSizePx;
  const textHeight = fontSizePx + authoredExtraLinesHeight([label], linePx);
  const rotation = axisTitleRotationRad(side, authoredRotation, authoredVerticalMode);
  let resolvedAnchorX = anchorX;
  let resolvedAnchorY = anchorY;
  if (manualLayout && chartRect) {
    const centre = manualAxisTitleCentre(
      manualLayout, chartRect, { x: anchorX, y: anchorY },
      { x: 0, y: 0, w: measureAuthoredTextWidth(ctx, label), h: textHeight }, rotation, fontSizePx, ptToPx,
    );
    resolvedAnchorX = centre.x;
    resolvedAnchorY = centre.y;
  } else if (wrapped && chartRect) {
    // A title longer than the plot starts at the left or upper end of it. Excel
    // then lets it run out of the chart; it is kept inside here.
    const [along, across] = axisTitleTurn(side, authoredRotation, authoredVerticalMode);
    const half = (along * (measureAuthoredTextWidth(ctx, label) + 2 * AXIS_TITLE_INSET_PT * ptToPx)
      + across * textHeight) / 2;
    const place = (anchor: number, start: number, size: number): number => half * 2 <= plotPx
      ? anchor : Math.max(start + half, Math.min(anchor - plotPx / 2 + half, start + size - half));
    if (side === 'horizontal') resolvedAnchorX = place(anchorX, chartRect.x, chartRect.w);
    else resolvedAnchorY = place(anchorY, chartRect.y, chartRect.h);
  }
  ctx.translate(resolvedAnchorX, resolvedAnchorY);
  if (rotation !== 0) ctx.rotate(rotation);
  const textWidth = measureAuthoredTextWidth(ctx, label);
  paintChartLabelBox(ctx, box, titleFrameRect({
    x: -textWidth / 2,
    y: -textHeight / 2,
    w: textWidth,
    h: textHeight,
  }, fontSizePx, ptToPx), ptToPx);
  ctx.textAlign = 'center'; ctx.textBaseline = 'middle';
  fillAuthoredText(ctx, label, 0, 0, linePx);
  ctx.restore();
}

/** Resolve the per-axis title color string for `drawAxisTitle`. Returns
 *  '#rrggbb' when the XML supplied a srgb color, else the legacy '#555'. */
function axisTitleColor(hex: string | null | undefined): string {
  return hex ? `#${hex}` : '#555';
}

/** Draw both axis titles for a cartesian chart (bar/line/area/scatter),
 *  anchored in the reserved outer gutter bands so they sit OUTSIDE the tick
 *  labels. `catTitlePx`/`valTitlePx` are the title font sizes the caller used
 *  to size `catTitleH`/`valTitleW`; the anchor centers each title within its
 *  band. Column/line/area/scatter use cat-bottom + val-left. Horizontal bars
 *  use cat-left + val-bottom because their value axis runs horizontally.
 *  Bold and italic are independent DrawingML character properties. The parser
 *  resolves authored/inherited OOXML values, including the regular-weight
 *  DrawingML base fallback. A hand-built public model that leaves bold unset
 *  retains the renderer's established bold compatibility fallback. The
 *  separate 10pt size fallback is the product policy in #1228. */
export function drawAxisTitles(
  ctx: CanvasRenderingContext2D,
  chart: ChartModel,
  x: number, y: number, w: number, h: number,
  px0: number, py0: number, pw: number, ph: number,
  legLeftW: number, legBottomH: number,
  catTitlePx: number, valTitlePx: number,
  horizontalValueAxis = false,
  // Outer limit of the value-title band when the value axis labels are at the
  // opposite edge: its right x, or its top y for a horizontal value axis.
  oppositeValueTitleEdge?: number,
  // Classic 2-D charts; the titles then stand as Office places them.
  extents?: AxisTitleExtents,
  // The same limit for the category title of horizontal bars at the right.
  oppositeCategoryTitleEdge?: number,
): void {
  const drawPrimaryTitle = (
    text: string,
    side: ChartAxisTitleSide,
    fontSizePx: number,
    bold: boolean,
    italic: boolean,
    color: string,
    fontFamily: string,
    authoredRotation: number | null | undefined,
    authoredVerticalMode: ChartModel['catAxisTitleVerticalMode'],
    manualLayout: ChartManualLayout | null | undefined,
    directStyle: ChartExStyle | null | undefined,
    fontSizeHpt: number | null | undefined,
    extent: number | undefined,
    oppositeEdge?: number,
  ): void => {
    // The frame outline is in points; the title font gives the host scale.
    const titlePtToPx = fontSizePx / axisTitleFontPx(fontSizeHpt, 1);
    const box = effectiveLinkedLabelBox(
      chart,
      directStyle ? { style: directStyle } : undefined,
      chart.chartStyleRoles?.axisTitle,
      rawLinkedChartStyleRole(chart, 'axisTitle'),
      true,
    );
    // A multi-line block's centre moves outward by half its extra thickness,
    // which `chartAxisTitleBands` reserved.
    const extra = axisTitleBreakThicknessPx(
      text, fontSizePx, side, authoredRotation, authoredVerticalMode,
    ) / 2;
    const crossSize = side === 'left' ? w : h;
    const centre = extent != null
      ? axisTitleCentrePx(extent, titlePtToPx)
      : axisTitleMargin(crossSize) + fontSizePx / 2 + extra;
    if (side === 'left') {
      drawAxisTitle(
        ctx, text,
        oppositeEdge != null
          ? oppositeEdge - centre
          : x + legLeftW + centre,
        py0 + ph / 2,
        side, fontSizePx, bold, italic, color, ph, fontFamily, authoredRotation,
        authoredVerticalMode, manualLayout, { x, y, w, h }, box,
        titlePtToPx, extent != null,
      );
      return;
    }
    drawAxisTitle(
      ctx, text,
      px0 + pw / 2,
      oppositeEdge != null
        ? oppositeEdge + centre
        : y + h - legBottomH - centre,
      side, fontSizePx, bold, italic, color, pw, fontFamily, authoredRotation,
      authoredVerticalMode, manualLayout, { x, y, w, h }, box,
      titlePtToPx, extent != null,
    );
  };
  if (chart.valAxisTitle) {
    drawPrimaryTitle(
      chart.valAxisTitle, horizontalValueAxis ? 'horizontal' : 'left',
      valTitlePx, chart.valAxisTitleFontBold ?? true, chart.valAxisTitleFontItalic ?? false,
      axisTitleColor(chart.valAxisTitleFontColor),
      chartFontFamily(chart, chart.valAxisTitleFontFace, 'major'), chart.valAxisTitleRotation,
      chart.valAxisTitleVerticalMode,
      chart.valAxisTitleManualLayout,
      chart.valAxisTitleStyle,
      chartTitleSizeHpt(chart, 'valAxisTitle'),
      extents?.val,
      oppositeValueTitleEdge,
    );
  }
  if (chart.catAxisTitle) {
    drawPrimaryTitle(
      chart.catAxisTitle, horizontalValueAxis ? 'left' : 'horizontal',
      catTitlePx, chart.catAxisTitleFontBold ?? true, chart.catAxisTitleFontItalic ?? false,
      axisTitleColor(chart.catAxisTitleFontColor),
      chartFontFamily(chart, chart.catAxisTitleFontFace, 'major'), chart.catAxisTitleRotation,
      chart.catAxisTitleVerticalMode,
      chart.catAxisTitleManualLayout,
      chart.catAxisTitleStyle,
      chartTitleSizeHpt(chart, 'catAxisTitle'),
      extents?.cat,
      oppositeCategoryTitleEdge,
    );
  }
}
