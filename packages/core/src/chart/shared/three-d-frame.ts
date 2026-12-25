// Plot area and axis places of 3-D charts with axes.
import type { ChartModel } from '../../types/chart';
import type { ChartLegendBands, ChartPad } from '../layout.js';
import { chartThreeDSurfaceThickness, type ChartThreeDProjection, type ThreeDPoint } from '../three-d.js';
import {
  axisLabelBox, axisTickSideLengthPx, axisTitleBandPx, axisTitleCentreFromPlotPx, categoryLabelDepth,
  categoryLabelReachPx, OFFICE_AXIS_PT,
  plotSideSpacePx, plotVerticalPads, primaryAxisTitleExtents, tickLabelBandPx, tickLabelGapPx, tickLabelReachPx,
  tickLabelWidthsPx,
} from './axis.js';
import { AXIS_OUTER_TEXT_MARGIN_PT } from '../layout.js';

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
  /** Width of the title of the series axis. */
  seriesTitle?: number;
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

/** The plot area of a 3-D chart with axes is that of the same 2-D chart
 *  (`OFFICE_AXIS_PT`), whatever the rotation: the labels then follow the axes of
 *  the box inside it. The names of a series axis take a band at the right whose
 *  gap is that of labels below an axis. Labels of a value axis that a rotation
 *  puts at the right (`valueRight`) take no band, nor do labels beside a `steep`
 *  axis at the bottom. Measured in Excel PDFs of 150
 *  charts of 240 to 720 pt with 6 to 20 pt labels; a series axis title and a
 *  series axis of horizontal bars are not measured. */
export function threeDPlotPads(
  ctx: CanvasRenderingContext2D, chart: ChartModel, { w, h }: { w: number; h: number }, ptToPx: number,
  titleH: number, legend: ChartLegendBands, labels: ThreeDFrameLabels, horizontal: boolean, valueRight: boolean,
  steep: boolean,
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
  const seriesBand = !horizontal && seriesAxis && labels.series.length > 0
    && shown(seriesAxis.hidden, seriesAxis.tickLabelPos)
    ? tickLabelBandPx(
      tickLabelGapPx(axisLabelBox(ctx, chart, seriesAxis), seriesPx, 'below', ptToPx, 0),
      widest(seriesAxis, seriesPx, labels.series), ptToPx,
    ) : 0;

  const titles = primaryAxisTitleExtents(ctx, chart, ptToPx, horizontal);
  const besideBand = horizontal ? categoryBand : valueRight ? 0 : valueBand;
  const belowBand = steep ? 0 : horizontal ? valueBand : categoryBand;
  const [besidePos, belowPos] = horizontal
    ? [chart.catAxisTickLabelPos, chart.valAxisTickLabelPos] : [chart.valAxisTickLabelPos, chart.catAxisTickLabelPos];
  const far = besidePos === 'high';
  const above = belowPos === 'high';
  const reach = horizontal && showsValues && labels.values.length > 0
    ? tickLabelReachPx(ctx, chart, 'val', valuePx, [[0, labels.values[0]], [1, labels.values[labels.values.length - 1]]], w)
    : horizontal || categoryBand === 0 ? [0, 0] as const
      : categoryLabelReachPx(ctx, chart, categories, categoriesNumeric, categoryPx, w);
  const leftSide = { band: far ? 0 : besideBand, title: horizontal ? titles.cat : titles.val };
  const rightSide = { band: Math.max(seriesBand, far ? besideBand : 0), title: seriesBand > 0 ? labels.seriesTitle ?? 0 : 0 };
  const bottomSide = { band: above ? 0 : belowBand, title: horizontal ? titles.val : titles.cat };
  const topSide = { band: above ? belowBand : 0 };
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

/** Whether the rotation puts the side of the first category at the right. */
export function threeDFirstCategoryRight(chart: ChartModel): boolean {
  const rotation = (chart.threeD?.rotationY ?? 20) % 360;
  const turned = chart.threeD?.rightAngleAxes !== true && rotation >= 90 && rotation < 270;
  return turned !== (chart.catAxisOrientation === 'maxMin');
}

/** Depth of the vertical axis at the model coordinate `x`: the near edge of the side
 *  that has the side wall, else the far one, so that it stands at the outside of the
 *  box (Excel PDFs with rotations around the vertical axis from 0 to 340 degrees). */
export function threeDVerticalAxisDepth({ front, topology }: ChartThreeDProjection, x: number): 0 | 1 {
  if (x > front.x && x < front.x + front.w) return topology.nearDepth;
  return (x <= front.x) === (topology.farX === 'min') ? topology.nearDepth : topology.farDepth;
}

/** Whether labels of the axis at the bottom of the box stand beside it because it is
 *  steep on screen. Excel PDFs put them below at 19 degrees and beside at 34, 47
 *  and more; the limit between is not known closer. */
export function threeDAxisSteep(start: ThreeDPoint, end: ThreeDPoint): boolean {
  return Math.abs(end.y - start.y) > Math.abs(end.x - start.x) / 2;
}

/** Centre of an automatic title beside the axis from `start` to `end`: at the
 *  middle of the axis, and as far from its outermost end as a 2-D title is from
 *  the plot (three Excel PDFs). */
export function threeDAxisTitleCentre(
  start: ThreeDPoint, end: ThreeDPoint, side: 'left' | 'right' | 'bottom', band: number, extent: number, ptToPx: number,
): ThreeDPoint {
  const away = axisTitleCentreFromPlotPx(band, extent, ptToPx);
  const middle = { x: (start.x + end.x) / 2, y: (start.y + end.y) / 2 };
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
