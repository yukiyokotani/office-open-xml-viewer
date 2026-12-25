// Plot area and axis places of 3-D charts with axes.
import type { ChartModel } from '../../types/chart';
import type { ChartLegendBands, ChartPad } from '../layout.js';
import { chartThreeDSurfaceThickness, type ChartThreeDProjection, type ThreeDPoint } from '../three-d.js';
import {
  axisLabelBox, axisTickSideLengthPx, horizontalTickLabelY, axisTitleBandPx, axisTitleCentreFromPlotPx, categoryLabelDepth,
  categoryLabelReachPx, OFFICE_AXIS_PT,
  plotSideSpacePx, plotVerticalPads, primaryAxisTitleExtents, tickLabelBandPx, tickLabelGapPx, tickLabelReachPx,
  tickLabelWidthsPx,
} from './axis.js';
import { AXIS_OUTER_TEXT_MARGIN_PT } from '../layout.js';
import { axisLabelLineHeightPx, fillAuthoredText } from '../chart-text-lines.js';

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
}

/** Whether the labels of the two axes at the bottom of the box stand beside them, see
 *  {@link threeDAxisSteep}. */
export interface ThreeDSteepAxes {
  category: boolean;
  series: boolean;
}

/** The plot area of a 3-D chart with axes is that of the same 2-D chart
 *  (`OFFICE_AXIS_PT`): labels take a band at the side at which the rotation puts them,
 *  and labels of one side share it. The labels then follow the axes of the box inside.
 *  Names beside the series axis have the gap of labels below an axis. A vertical axis
 *  that the rotation turns to the right takes no band. Measured in Excel PDFs of 430
 *  charts of 240 to 720 pt with 6 to 20 pt labels at 24 rotations. */
export function threeDPlotPads(
  ctx: CanvasRenderingContext2D, chart: ChartModel, { w, h }: { w: number; h: number }, ptToPx: number,
  titleH: number, legend: ChartLegendBands, labels: ThreeDFrameLabels, horizontal: boolean, steep: ThreeDSteepAxes,
): ThreeDPlotPads {
  const { valuePx, categoryPx, seriesPx, categories, categoriesNumeric } = labels;
  const seriesAxis = chart.threeD?.seriesAxis;
  const shown = (hidden: boolean | null | undefined, position: string | null | undefined): boolean =>
    !hidden && position !== 'none';
  // Library policy: labels of one side take at most 0.4 of the chart.
  const widest = (axis: 'cat' | 'val' | NonNullable<typeof seriesAxis>, fontPx: number, texts: readonly string[]): number =>
    Math.min(w * 0.4, Math.max(0, ...tickLabelWidthsPx(ctx, chart, axis, fontPx, texts)));
  const lineH = (axis: 'cat' | 'val', fontPx: number): number => (axisLabelBox(ctx, chart, axis)?.height ?? 1) * fontPx;
  const band = (axis: 'cat' | 'val', fontPx: number, side: 'beside' | 'below', extent: number): number => tickLabelBandPx(
    tickLabelGapPx(axisLabelBox(ctx, chart, axis), fontPx, side, ptToPx, 0, axis === 'cat' ? chart.catAxisLabelOffsetPercent : null),
    extent, ptToPx,
  );
  const showsValues = shown(chart.valAxisHidden, chart.valAxisTickLabelPos);
  const valueLineH = lineH('val', valuePx);
  const valueBand = !showsValues ? 0 : horizontal
    ? band('val', valuePx, 'below', valueLineH) : band('val', valuePx, 'beside', widest('val', valuePx, labels.values));
  const categoryLineH = lineH('cat', categoryPx);
  const categoryBand = !shown(chart.catAxisHidden, chart.catAxisTickLabelPos) ? 0 : horizontal
    ? band('cat', categoryPx, 'beside', widest('cat', categoryPx, categories))
    : band('cat', categoryPx, 'below', categoryLabelDepth(
      ctx, chart, categories, categoriesNumeric, categoryPx, categoryLineH, h - titleH - legend.legTopH - legend.legBottomH, w,
      () => null,
    ).depth);
  const seriesBand = seriesAxis && labels.series.length > 0
    && shown(seriesAxis.hidden, seriesAxis.tickLabelPos)
    ? tickLabelBandPx(
      tickLabelGapPx(axisLabelBox(ctx, chart, seriesAxis), seriesPx, 'below', ptToPx, 0),
      steep.series ? widest(seriesAxis, seriesPx, labels.series) : (axisLabelBox(ctx, chart, seriesAxis)?.height ?? 1) * seriesPx,
      ptToPx,
    ) : 0;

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
  const besideSeries = steep.series ? seriesBand : 0;
  const flatSeries = steep.series ? 0 : seriesBand;
  // With categories in reverse order the series axis is at the opposite edge.
  const namesRight = seriesRight !== mirrored;
  // Labels of a steep axis at the bottom stand at the other side of the series axis.
  const besideBelow = steep.category && belowBand > 0
    ? horizontal ? band('val', valuePx, 'beside', widest('val', valuePx, labels.values))
      : band('cat', categoryPx, 'beside', widest('cat', categoryPx, categories)) : 0;
  const besideTitle = turned ? 0 : horizontal ? titles.cat : titles.val;
  const seriesTitle = seriesBand > 0 ? labels.seriesTitle : undefined;
  const sideTitle = steep.series ? seriesTitle?.width ?? 0 : 0;
  const leftSide = {
    band: Math.max(far ? 0 : besideBand, seriesRight ? besideBelow : 0, namesRight ? 0 : besideSeries),
    title: Math.max(mirrored ? 0 : besideTitle, namesRight ? 0 : sideTitle),
  };
  const rightSide = {
    band: Math.max(far ? besideBand : 0, seriesRight ? 0 : besideBelow, namesRight ? besideSeries : 0),
    title: Math.max(mirrored ? besideTitle : 0, namesRight ? sideTitle : 0),
  };
  const bottomSide = {
    band: Math.max(above || steep.category ? 0 : belowBand, mirrored ? 0 : flatSeries),
    title: Math.max(horizontal ? titles.val : titles.cat, steep.series || mirrored ? 0 : seriesTitle?.height ?? 0),
  };
  const topSide = { band: Math.max(above && !steep.category ? belowBand : 0, mirrored ? flatSeries : 0) };
  const [left, right] = plotSideSpacePx(w, ptToPx, [leftSide, rightSide], { reach });
  const vertical = plotVerticalPads(h, ptToPx, {
    bottom: bottomSide, top: topSide, lineH: !horizontal && showsValues ? valueLineH : 0,
  }, titleH + legend.legTopH, legend.legBottomH);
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
    valueBand, categoryBand, seriesBand,
  };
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

/** Draw the names at the series axis in the current font. Excel leaves names out where
 *  they would run into each other. */
export function drawThreeDSeriesNames(
  ctx: CanvasRenderingContext2D, chart: ChartModel, axis: ThreeDSeriesAxisLine, names: readonly string[],
  depthOf: (index: number) => number, fontPx: number, ptToPx: number,
): void {
  const spec = chart.threeD?.seriesAxis;
  const box = axisLabelBox(ctx, chart, spec);
  const beside = axis.outward.y === 0;
  let skip = Math.max(1, Math.floor(spec?.tickLabelSkip ?? 1));
  if (spec?.tickLabelSkip == null && names.length > 1) {
    const [first, second] = [axis.at(depthOf(0)), axis.at(depthOf(1))];
    const step = beside ? Math.abs(second.y - first.y) : Math.abs(second.x - first.x);
    const size = beside ? (box?.height ?? 1) * fontPx : Math.max(...tickLabelWidthsPx(ctx, chart, spec ?? 'cat', fontPx, names));
    skip = Math.max(1, Math.min(names.length, Math.ceil(size / Math.max(step, 1e-6))));
  }
  const gap = tickLabelGapPx(box, fontPx, beside ? 'beside' : 'below', ptToPx, 0);
  ctx.textAlign = !beside ? 'center' : axis.outward.x < 0 ? 'right' : 'left';
  if (beside) ctx.textBaseline = 'middle';
  for (let index = 0; index < names.length; index += skip) {
    const point = axis.at(depthOf(index));
    const y = beside ? point.y : horizontalTickLabelY(ctx, box, fontPx, point.y, gap, axis.outward.y < 0);
    fillAuthoredText(ctx, names[index], point.x + axis.outward.x * gap, y, axisLabelLineHeightPx(fontPx));
  }
}

/** Slopes of the two axes at the bottom of the box. */
export function threeDSteepAxes(projection: ChartThreeDProjection): ThreeDSteepAxes {
  const { front, topology: { nearDepth, farDepth } } = projection;
  const y = front.y + front.h;
  const x = threeDSeriesAxisX(projection);
  return {
    category: threeDAxisSteep(projection.project(front.x, y, nearDepth), projection.project(front.x + front.w, y, nearDepth)),
    series: threeDAxisSteep(projection.project(x, y, nearDepth), projection.project(x, y, farDepth)),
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
