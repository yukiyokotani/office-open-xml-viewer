// Plot area and axis places of 3-D charts with axes.
import type { ChartModel, ChartThreeDSeriesAxis } from '../../types/chart';
import type { ChartLegendBands, ChartPad } from '../layout.js';
import { chartThreeDSurfaceThickness, type ChartThreeDProjection, type ThreeDPoint, type ThreeDRect } from '../three-d.js';
import {
  axisLabelBox, axisLabelFontCss, axisTickSideLengthPx, horizontalTickLabelY, axisTitleBandPx, axisTitleCentreFromPlotPx,
  categoryLabelDepth, categoryLabelReachPx, cutLabelLines, OFFICE_AXIS_PT,
  plotSideSpacePx, plotVerticalPads, primaryAxisTitleExtents, tickLabelBandPx, tickLabelGapPx, tickLabelReachPx,
  tickLabelWidthsPx, turnedLabelHangs, turnedLabelRisePx, turnedLabelStartsAtTick,
} from './axis.js';
import { planCategoryLabels, sideCategoryLabelSkip } from './category-label-plan.js';
import { AXIS_OUTER_TEXT_MARGIN_PT } from '../layout.js';
import { authoredLineCount, axisLabelLineHeightPx, fillAuthoredText, measureAuthoredTextWidth } from '../chart-text-lines.js';

export interface ThreeDFrameLabels {
  values: readonly string[];
  categories: readonly string[];
  categoriesNumeric: boolean | undefined;
  /** Names at the series axis, none without the axis. */
  series: readonly string[];
  /** Text sizes in px. */
  valuePx: number;
  categoryPx: number;
  seriesPx: number;
  /** Extent of the title of the series axis. */
  seriesTitle?: { width: number; height: number };
}

export interface ThreeDPlotPads {
  /** Around the automatic plot area, in which the 3-D box is fitted. */
  pad: ChartPad;
  /** What an authored outer plot area holds besides that. */
  outer: ChartPad;
  /** Space of the labels of each axis, with the margin outside them. */
  valueBand: number;
  categoryBand: number;
  seriesBand: number;
  names: ThreeDSeriesNames;
}

/** Names at the series axis as they are drawn. */
export interface ThreeDSeriesNames {
  texts: readonly string[];
  /** Angle in radians. */
  turn: number;
  /** Series from one name to the next. */
  skip: number;
  /** Height of a line. */
  linePx: number;
  /** Length of the longest, a left out one included. The ellipsis of a cut name does not
   *  count, as in Excel. */
  lengthPx: number;
}

/** Smallest automatic plot. Excel PDFs of charts of 100 by 71 pt with a legend keep
 *  3.8 pt. */
export const THREE_D_PLOT_FLOOR_PT = 3.75;

/** Whether the labels of the two axes at the bottom of the box stand beside them, see
 *  {@link threeDAxisSteep}, and the least distance on screen from one category or
 *  series to the next along the side at which its labels stand. */
export interface ThreeDSteepAxes {
  category: boolean;
  series: boolean;
  categoryStep: number;
  seriesStep: number;
  /** Start and end of the axis at the bottom of the box as fractions of the plot width. */
  span: readonly [number, number];
}

/** The axes at the default rotation, before there is a box. */
export const THREE_D_LEVEL_AXES: ThreeDSteepAxes = { category: false, series: true, categoryStep: Infinity, seriesStep: Infinity, span: [0, 1] };

/** The plot area of a 3-D chart with axes is that of the same 2-D chart
 *  (`OFFICE_AXIS_PT`): labels take a band at the side at which the rotation puts them,
 *  and labels of one side share it. The labels then follow the axes of the box inside.
 *  Names beside the series axis have the gap of labels below an axis. A vertical axis
 *  that the rotation turns to the right takes no band. Measured in Excel PDFs of 449
 *  charts of 240 to 720 pt with 6 to 20 pt labels at 24 rotations. */
export function threeDPlotPads(
  ctx: CanvasRenderingContext2D, chart: ChartModel, { w, h }: { w: number; h: number }, ptToPx: number,
  titleH: number, legend: ChartLegendBands, labels: ThreeDFrameLabels, horizontal: boolean, steep: ThreeDSteepAxes,
): ThreeDPlotPads {
  const { valuePx, categoryPx, seriesPx, categories, categoriesNumeric } = labels;
  const seriesAxis: Partial<ChartThreeDSeriesAxis> = chart.threeD?.seriesAxis ?? {};
  const shown = (hidden: boolean | null | undefined, position: string | null | undefined): boolean =>
    !hidden && position !== 'none';
  const widest = (axis: 'cat' | 'val' | typeof seriesAxis, fontPx: number, texts: readonly string[]): number =>
    Math.max(0, ...tickLabelWidthsPx(ctx, chart, axis, fontPx, texts));
  const lineH = (axis: 'cat' | 'val', fontPx: number): number => (axisLabelBox(ctx, chart, axis)?.height ?? 1) * fontPx;
  const band = (axis: 'cat' | 'val', fontPx: number, side: 'beside' | 'below', extent: number): number => tickLabelBandPx(
    tickLabelGapPx(axisLabelBox(ctx, chart, axis), fontPx, side, ptToPx, 0, axis === 'cat' ? chart.catAxisLabelOffsetPercent : null),
    extent, ptToPx,
  );
  // Library policy: names beside the category axis take at most 0.4 of the chart.
  const besideCategories = Math.min(w * 0.4, widest('cat', categoryPx, categories));
  const showsValues = shown(chart.valAxisHidden, chart.valAxisTickLabelPos);
  const valueLineH = lineH('val', valuePx);
  const valueBand = !showsValues ? 0 : horizontal
    ? band('val', valuePx, 'below', valueLineH) : band('val', valuePx, 'beside', widest('val', valuePx, labels.values));
  const categoryLineH = lineH('cat', categoryPx) * Math.max(1, ...categories.map(authoredLineCount));
  const showsCategories = shown(chart.catAxisHidden, chart.catAxisTickLabelPos);
  const depth = categoryLabelDepth(
    ctx, chart, categories, categoriesNumeric, categoryPx, categoryLineH, h - titleH - legend.legTopH - legend.legBottomH, w,
    () => null,
  );
  const categoryBand = !showsCategories ? 0 : horizontal
    ? band('cat', categoryPx, 'beside', besideCategories) : band('cat', categoryPx, 'below', depth.depth);

  const titles = primaryAxisTitleExtents(ctx, chart, ptToPx, horizontal);
  const reversed = chart.catAxisOrientation === 'maxMin';
  const { turned, seriesRight } = threeDTurn(chart);
  // The vertical axis stands at the first category, the value axis of bars at the first
  // category of the vertical axis.
  const mirrored = !horizontal && reversed;
  const besideBand = turned ? 0 : horizontal ? categoryBand : valueBand;
  const belowBand = horizontal ? valueBand : categoryBand;
  const [besidePos, belowPos] = horizontal
    ? [chart.catAxisTickLabelPos, chart.valAxisTickLabelPos] : [chart.valAxisTickLabelPos, chart.catAxisTickLabelPos];
  const far = (besidePos === 'high') !== mirrored;
  const above = (belowPos === 'high') !== (horizontal && reversed);
  const reach = horizontal && showsValues && labels.values.length > 0
    ? tickLabelReachPx(ctx, chart, 'val', valuePx, [[0, labels.values[0]], [1, labels.values[labels.values.length - 1]]], w)
    : horizontal || categoryBand === 0 ? [0, 0] as const
      : categoryLabelReachPx(ctx, chart, categories, categoriesNumeric, categoryPx, w);
  // With categories in reverse order the series axis is at the opposite edge.
  const namesRight = seriesRight !== mirrored;
  // Labels of a steep axis at the bottom stand at the other side of the series axis.
  const besideBelow = steep.category && belowBand > 0
    ? horizontal ? band('val', valuePx, 'beside', widest('val', valuePx, labels.values))
      : band('cat', categoryPx, 'beside', besideCategories) : 0;
  const besideTitle = turned ? 0 : horizontal ? titles.cat : titles.val;
  const named = labels.series.length > 0 && shown(seriesAxis.hidden, seriesAxis.tickLabelPos);
  const seriesTitle = seriesAxis.hidden ? undefined : labels.seriesTitle;
  const sideTitle = steep.series ? seriesTitle?.width ?? 0 : 0;
  const hangs = horizontal || steep.category || categoryBand === 0 ? [] : turnedLabelHangs(
    ctx, chart, categories, categoriesNumeric, categoryPx, { above, maxWidthPx: depth.maxWidthPx, datePlans: depth.datePlans },
  ).map(hang => ({ ...hang, at: steep.span[0] + hang.at * (steep.span[1] - steep.span[0]) }));
  /** The sides with `beside` px of names beside the series axis or `flat` px below it. */
  const layOut = (beside: number, flat: number) => {
    const leftSide = {
      band: Math.max(far ? 0 : besideBand, seriesRight ? besideBelow : 0, namesRight ? 0 : beside),
      title: Math.max(mirrored ? 0 : besideTitle, namesRight ? 0 : sideTitle),
    };
    const rightSide = {
      band: Math.max(far ? besideBand : 0, seriesRight ? 0 : besideBelow, namesRight ? beside : 0),
      title: Math.max(mirrored ? besideTitle : 0, namesRight ? sideTitle : 0),
    };
    const bottomSide = {
      band: Math.max(above || steep.category ? 0 : belowBand, mirrored ? 0 : flat),
      title: Math.max(horizontal ? titles.val : titles.cat, steep.series || mirrored ? 0 : seriesTitle?.height ?? 0),
    };
    const topSide = { band: Math.max(above && !steep.category ? belowBand : 0, mirrored ? flat : 0) };
    const [left, right] = plotSideSpacePx(
      w, ptToPx, [leftSide, rightSide], { reach, hangs, hangSize: w - legend.legLeftW - legend.legRightW },
    );
    const vertical = plotVerticalPads(h, ptToPx, {
      bottom: bottomSide, top: topSide, lineH: !horizontal && showsValues ? valueLineH : 0,
    }, titleH + legend.legTopH, legend.legBottomH);
    return { left, right, vertical, leftSide, rightSide, bottomSide, topSide };
  };
  // Excel gives the names at most half of what the rest leaves, whatever the type, the
  // rotation or the font size (267 PDFs with names of 8 to 80 letters).
  let names: ThreeDSeriesNames = { texts: [], turn: 0, skip: 1, linePx: 0, lengthPx: 0 };
  let seriesBand = 0;
  if (named) {
    const { leftSide, rightSide, vertical } = layOut(0, 0);
    const free = plotSideSpacePx(w, ptToPx, [leftSide, rightSide]);
    const box = axisLabelBox(ctx, chart, seriesAxis);
    const line = (box?.height ?? 1) * seriesPx;
    names = planSeriesNames(
      ctx, chart, labels.series, seriesPx, steep, line,
      free.reduce((room, side) => room - side.labels - side.title, w - legend.legLeftW - legend.legRightW) / 2,
      (h - vertical.t - legend.legBottomH - titles.cat) / 2,
    );
    seriesBand = tickLabelBandPx(
      tickLabelGapPx(box, seriesPx, 'below', ptToPx, 0), steep.series ? names.lengthPx
        : Math.sin(-names.turn) * names.lengthPx + Math.cos(names.turn) * line, ptToPx,
    );
  }
  const { left, right, vertical, leftSide, rightSide, bottomSide, topSide } = layOut(
    steep.series ? seriesBand : 0, steep.series ? 0 : seriesBand,
  );
  const outer = (side: { band: number; title?: number }): number => (side.band > 0
    ? side.band + (AXIS_OUTER_TEXT_MARGIN_PT - OFFICE_AXIS_PT.edge) * ptToPx : 0)
    + (side.title ? axisTitleBandPx(side.title, ptToPx) : 0);
  return {
    pad: {
      ...vertical,
      l: legend.legLeftW + left.labels + left.title, r: legend.legRightW + right.labels + right.title,
    },
    outer: {
      t: Math.max(outer(topSide), !horizontal && showsValues ? valuePx / 2 + AXIS_OUTER_TEXT_MARGIN_PT * ptToPx : 0),
      r: outer(rightSide), b: outer(bottomSide), l: outer(leftSide),
    },
    valueBand, categoryBand, seriesBand, names,
  };
}

/** Names below a flat series axis turn by 45 degrees, else upright, where they do not
 *  fit side by side, as in Excel; `maxW` and `maxH` limit their text. */
function planSeriesNames(
  ctx: CanvasRenderingContext2D, chart: ChartModel, names: readonly string[], fontPx: number, steep: ThreeDSteepAxes,
  line: number, maxW: number, maxH: number,
): ThreeDSeriesNames {
  const spec: Partial<ChartThreeDSeriesAxis> = chart.threeD?.seriesAxis ?? {};
  // Far more letters than fit, so that the search for the cut stays short.
  const most = 64 + Math.ceil(16 * Math.max(0, maxW) / fontPx);
  const series = names.map(name => name.slice(0, most));
  const authored = spec.tickLabelSkip == null ? null : Math.max(1, Math.floor(spec.tickLabelSkip));
  const least = (size: number): number => authored
    ?? Math.max(1, Math.min(series.length, Math.ceil(size / Math.max(steep.seriesStep, 1e-6) - 1e-6)));
  const shownAt = (skip: number): string[] => series.filter((_, index) => index % skip === 0);
  let turn = 0;
  let skip = least(line);
  let max = maxW;
  if (!steep.series && Math.max(0, ...tickLabelWidthsPx(ctx, chart, spec, fontPx, shownAt(authored ?? 1)))
    > steep.seriesStep * (authored ?? 1)) {
    turn = line <= steep.seriesStep * (authored ?? 1) * Math.SQRT1_2 ? -Math.PI / 4 : -Math.PI / 2;
    max = Math.min(maxW, (maxH - Math.cos(turn) * line) / Math.sin(-turn));
  } else if (!steep.series) skip = authored ?? 1;
  const previous = ctx.font;
  ctx.font = axisLabelFontCss(chart, spec, fontPx);
  let length = 0;
  const texts = series.map(name => {
    const whole = measureAuthoredTextWidth(ctx, name);
    const text = whole <= max ? name : cutLabelLines(ctx, [name.replace(/\s+/g, ' '), ''], 1, max)[0];
    length = Math.max(length, text === name ? whole : ctx.measureText(text.slice(0, -1)).width);
    return text;
  });
  ctx.font = previous;
  return { texts, turn, skip, linePx: line, lengthPx: length };
}

/** The chart with the interval and the angle of its category labels, `fontPx` high. The
 *  labels have the narrowest category of the projected axis (126 Excel PDFs). */
export function threeDCategoryChart(
  ctx: CanvasRenderingContext2D, chart: ChartModel, categories: readonly string[], numeric: boolean | undefined,
  fontPx: number, steep: ThreeDSteepAxes, horizontal: boolean,
): ChartModel {
  if (!Number.isFinite(steep.categoryStep)) return chart;
  const axisPx = steep.categoryStep * categories.length;
  if (horizontal || steep.category) {
    const flat = { ...chart, catAxisLabelRotation: 0 };
    return { ...flat, catAxisTickLabelSkip: sideCategoryLabelSkip(ctx, flat, categories, fontPx, axisPx) };
  }
  // Excel keeps the first label where the axis is shorter than a line is high.
  if (chart.catAxisTickLabelSkip == null && axisPx < (axisLabelBox(ctx, chart, 'cat')?.height ?? 0) * fontPx) {
    return { ...chart, catAxisTickLabelSkip: categories.length };
  }
  // The scene has no date axis.
  return { ...chart, ...planCategoryLabels(ctx, { ...chart, catAxisIsDate: false }, categories, numeric, fontPx, axisPx) };
}

/** Whether the scene planned with the axes `from` has to be planned again with those of
 *  its own box, `to`. */
export function threeDAxesChange(from: ThreeDSteepAxes, to: ThreeDSteepAxes, names: ThreeDSeriesNames): boolean {
  return from.category !== to.category
    || (names.texts.length > 0 && (from.series !== to.series || !to.series || to.seriesStep < names.linePx));
}

/** Sides at which the rotation puts the axes: whether the first category stands at the
 *  right, and whether the series axis does, which is opposite the side wall. */
function threeDTurn(chart: ChartModel): { turned: boolean; seriesRight: boolean } {
  const rotation = (chart.threeD?.rotationY ?? 20) % 360;
  if (chart.threeD?.rightAngleAxes === true) return { turned: false, seriesRight: rotation < 180 };
  return { turned: rotation >= 90 && rotation < 270, seriesRight: rotation % 180 < 90 };
}

/** Depth of the vertical axis at the model coordinate `x`: the near edge of the side
 *  that has the side wall, else the far one, so that it stands at the outside of the
 *  box (Excel PDFs with rotations around the vertical axis from 0 to 340 degrees). */
export function threeDVerticalAxisDepth({ front, topology }: ChartThreeDProjection, x: number): 0 | 1 {
  if (x > front.x && x < front.x + front.w) return topology.nearDepth;
  return (x <= front.x) === (topology.farX === 'min') ? topology.nearDepth : topology.farDepth;
}

/** Whether labels of an axis at the bottom of the box stand beside it because it is
 *  steep on screen. Excel PDFs put those of the category and the series axis below up
 *  to a slope of 0.66 and beside from 0.67. */
export function threeDAxisSteep(start: ThreeDPoint, end: ThreeDPoint): boolean {
  return Math.abs(end.y - start.y) * 1.5 > Math.abs(end.x - start.x);
}

/** Model side of the series axis, the edge of the floor opposite the side wall. */
export function threeDSeriesAxisX({ front, topology }: ChartThreeDProjection): number {
  return topology.farX === 'min' ? front.x + front.w : front.x;
}

export interface ThreeDSeriesAxisLine {
  start: ThreeDPoint;
  end: ThreeDPoint;
  at: (depth: number) => ThreeDPoint;
  /** Side of the names. */
  side: 'left' | 'right' | 'bottom' | 'top';
  outward: ThreeDPoint;
}

/** The series axis on screen. With categories in reverse order the vertical chart has it
 *  at the opposite edge, at the top of the side wall (four Excel PDFs). */
export function threeDSeriesAxisLine(projection: ChartThreeDProjection, chart: ChartModel, horizontal: boolean): ThreeDSeriesAxisLine {
  const { front, topology: { nearDepth, farDepth } } = projection;
  const opposite = !horizontal && chart.catAxisOrientation === 'maxMin';
  const x = threeDSeriesAxisX(projection);
  const modelX = opposite ? 2 * front.x + front.w - x : x;
  const modelY = opposite ? front.y : threeDFloorEdgeY(projection, chart, front.y + front.h);
  const at = (depth: number): ThreeDPoint => projection.project(modelX, modelY, depth);
  const [start, end] = [at(nearDepth), at(farDepth)];
  const steep = threeDAxisSteep(start, end);
  const outward = screenAnnotationOutward(
    start, end, projection.project(front.x + front.w / 2, front.y + front.h / 2, 0.5), steep ? 'horizontal' : 'vertical',
  );
  return { start, end, at, outward, side: steep ? outward.x < 0 ? 'left' : 'right' : outward.y < 0 ? 'top' : 'bottom' };
}

/** Draw a label `gapPx` below a point of an axis, or above it, turned by `rotation`. */
export function drawAngledAxisLabel(
  ctx: CanvasRenderingContext2D, label: string, point: ThreeDPoint, rotation: number, above: boolean,
  box: ReturnType<typeof axisLabelBox>, fontPx: number, gapPx: number,
): void {
  // Authored line breaks start new lines this far apart (outward from the
  // axis when flat, perpendicular to rotated text and centred as a block).
  const lineHeightPx = axisLabelLineHeightPx(fontPx);
  if (rotation === 0) {
    ctx.textAlign = 'center';
    fillAuthoredText(
      ctx, label, point.x, horizontalTickLabelY(ctx, box, fontPx, point.y, gapPx, above), lineHeightPx,
    );
    return;
  }
  ctx.save();
  ctx.translate(point.x, point.y + (above ? -1 : 1) * (gapPx + turnedLabelRisePx(label, rotation, fontPx)));
  ctx.rotate(rotation);
  ctx.textAlign = turnedLabelStartsAtTick(rotation, above) ? 'left' : 'right';
  ctx.textBaseline = 'middle';
  fillAuthoredText(ctx, label, 0, 0, lineHeightPx);
  ctx.restore();
}

/** Draw the names at the series axis in the current font. Excel leaves names out where
 *  they would run into each other. */
export function drawThreeDSeriesNames(
  ctx: CanvasRenderingContext2D, chart: ChartModel, axis: ThreeDSeriesAxisLine, names: ThreeDSeriesNames,
  depthOf: (index: number) => number, fontPx: number, ptToPx: number,
): void {
  const box = axisLabelBox(ctx, chart, chart.threeD?.seriesAxis);
  const beside = axis.outward.y === 0;
  const gap = tickLabelGapPx(box, fontPx, beside ? 'beside' : 'below', ptToPx, 0);
  for (let index = 0; index < names.texts.length; index += names.skip) {
    const point = axis.at(depthOf(index));
    if (!beside) {
      drawAngledAxisLabel(ctx, names.texts[index], point, names.turn, axis.outward.y < 0, box, fontPx, gap);
      continue;
    }
    ctx.textAlign = axis.outward.x < 0 ? 'right' : 'left';
    ctx.textBaseline = 'middle';
    fillAuthoredText(ctx, names.texts[index], point.x + axis.outward.x * gap, point.y, axisLabelLineHeightPx(fontPx));
  }
}

/** The two axes at the bottom of the box on screen; `horizontal` bars have their
 *  categories on the vertical one. */
export function threeDSteepAxes(
  projection: ChartThreeDProjection, plot: ThreeDRect, categories: number, series: number, horizontal: boolean,
): ThreeDSteepAxes {
  const { front, project, topology: { nearDepth, farDepth } } = projection;
  const y = front.y + front.h;
  const x = threeDSeriesAxisX(projection);
  const along = (t: number): ThreeDPoint => project(front.x + t * front.w, y, nearDepth);
  const category = threeDAxisSteep(along(0), along(1));
  const steepSeries = threeDAxisSteep(project(x, y, nearDepth), project(x, y, farDepth));
  /** Perspective makes the intervals at one end the narrowest. */
  const least = (count: number, at: (t: number) => ThreeDPoint, side: 'x' | 'y'): number => {
    const step = (t: number): number => Math.abs(at(t + 1 / count)[side] - at(t)[side]);
    return Math.min(step(0), step(1 - 1 / count));
  };
  return {
    category, series: steepSeries, span: [(along(0).x - plot.x) / plot.w, (along(1).x - plot.x) / plot.w],
    categoryStep: categories < 1 ? Infinity : horizontal
      ? least(categories, t => project(front.x, front.y + t * front.h, nearDepth), 'y')
      : least(categories, along, category ? 'y' : 'x'),
    seriesStep: series < 1 ? Infinity
      : least(series, t => project(x, y, nearDepth + t * (farDepth - nearDepth)), steepSeries ? 'y' : 'x'),
  };
}

/** Centre of an automatic title beside the axis from `start` to `end`: at the
 *  middle of the axis, and as far from its outermost end as a 2-D title is from
 *  the plot (three Excel PDFs). */
export function threeDAxisTitleCentre(
  start: ThreeDPoint, end: ThreeDPoint, side: ThreeDSeriesAxisLine['side'], band: number, extent: number, ptToPx: number,
): ThreeDPoint {
  const away = axisTitleCentreFromPlotPx(band, extent, ptToPx);
  const middle = { x: (start.x + end.x) / 2, y: (start.y + end.y) / 2 };
  if (side === 'top') return { x: middle.x, y: Math.min(start.y, end.y) - away };
  return side === 'bottom' ? { x: middle.x, y: Math.max(start.y, end.y) + away }
    : { x: side === 'left' ? Math.min(start.x, end.x) - away : Math.max(start.x, end.x) + away, y: middle.y };
}

/** Direction away from the scene of the ticks and labels at an axis: the horizontal
 *  or vertical part of the perpendicular of the axis that points away from it. */
export function screenAnnotationOutward(
  axisStart: ThreeDPoint,
  axisEnd: ThreeDPoint,
  projectedSceneCenter: ThreeDPoint,
  screenDirection: 'horizontal' | 'vertical',
): ThreeDPoint {
  const dx = axisEnd.x - axisStart.x;
  const dy = axisEnd.y - axisStart.y;
  const side = dx * (projectedSceneCenter.y - axisStart.y) - dy * (projectedSceneCenter.x - axisStart.x) < 0 ? 1 : -1;
  return screenDirection === 'horizontal'
    ? { x: -dy * side < 0 ? -1 : 1, y: 0 }
    : { x: 0, y: dx * side < 0 ? -1 : 1 };
}

/** Office paints 3-D ticks as screen annotations: those of the value and series
 * axes are horizontal and those of the category axis vertical even when the
 * projected axis is sloped. They are as long as those of 2-D charts. */
export function projectedAxisTick(
  ctx: CanvasRenderingContext2D,
  mode: string | null | undefined,
  anchor: ThreeDPoint,
  outward: ThreeDPoint,
  level: 'major' | 'minor',
  labelAscentPx: number | undefined,
  ptToPx: number,
): void {
  if (!mode || mode === 'none') return;
  const length = axisTickSideLengthPx(mode, level, undefined, ptToPx, labelAscentPx);
  const outer = mode === 'out' || mode === 'cross' ? length : 0;
  const inner = mode === 'in' || mode === 'cross' ? length : 0;
  ctx.beginPath();
  ctx.moveTo(anchor.x + outward.x * outer, anchor.y + outward.y * outer);
  ctx.lineTo(anchor.x - outward.x * inner, anchor.y - outward.y * inner);
  ctx.stroke();
}

/** An axis at the bottom of the box follows the lower edge of the floor slab. */
export function threeDFloorEdgeY(projection: ChartThreeDProjection, chart: ChartModel, y: number): number {
  const { front } = projection;
  return y >= front.y + front.h ? y + chartThreeDSurfaceThickness(front.h, chart.threeD?.floor?.thicknessPercent) : y;
}

/** The labels of an axis at the side wall stand outside its slab. The axis itself
 *  stays at the box. */
export function threeDSideWallEdgeX(projection: ChartThreeDProjection, chart: ChartModel, x: number): number {
  const { front, topology } = projection;
  const right = topology.farX === 'max';
  if (x !== (right ? front.x + front.w : front.x)) return x;
  return x + (right ? 1 : -1) * chartThreeDSurfaceThickness(front.h, chart.threeD?.sideWall?.thicknessPercent);
}
