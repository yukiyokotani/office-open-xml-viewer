// Axes of cartesian 3-D charts: walls, gridlines, axis lines, ticks and titles.
import type { ChartModel, ChartRect } from '../types/chart.js';
import { chartImageFillSource, chartFillRenderedSize } from './image-fill.js';
import {
  paintChartThreeDSurfacePicture,
  chartThreeDSurfacePictureSizePt,
} from './three-d-surface-picture.js';
import { EMU_PER_PT } from '../units.js';
import { pptxPresetDashArray } from '../draw/dash.js';
import {
  axisLabelAscentPx,
  axisLabelBox,
  axisLabelFontCss,
  catAxisReversed,
  primaryAxisTitleExtents,
  manualAxisTitleCentre,
} from './shared/axis.js';
import {
  drawThreeDSeriesNames,
  projectedAxisTick,
  screenAnnotationOutward,
  threeDSeriesAxisLine,
  threeDAxisSteep,
  threeDAxisTitleCentre,
  threeDSeriesAxisX,
  threeDFloorEdgeY,
  threeDVerticalAxisDepth,
  type ThreeDPlotPads,
} from './shared/three-d-frame.js';
import { planNumericValueAxis, type NumericValueAxisPlan } from './axis-scale.js';
import {
  axisTitleFontPx,
  axisTitleRotationRad,
  chartTextFontSizePx,
  titleExtraLinesPx,
  type ChartAxisTitleSide,
} from './layout.js';
import { elideToWidth } from './text-elide.js';
import {
  authoredTextLines,
  fillAuthoredText,
  measureAuthoredTextWidth,
} from './chart-text-lines.js';
import { chartFontCss } from './shared/fonts.js';
import {
  planChartThreeDSurfaceGridSegments,
  planChartThreeDSurfaceGeometry,
  type ChartThreeDProjection,
  type ThreeDScenePoint,
} from './three-d.js';
import {
  categoryGridlineFractions,
  categoryMinorGridlineFractions,
  categoryPositionFraction,
} from './category-spacing.js';
import { resolveNativeFill as resolveFill } from '../shape/paint.js';
import { chartThreeDSurfacePaint } from './style-paint.js';
import { drawingmlLineDashArray } from '../draw/dash.js';
import { canvasLineJoin } from '../draw/line-join';
import { type Point, polygon } from './three-d-faces.js';
import { chartFontFamily } from './three-d-text-font.js';

function drawThreeDAxisTitle(
  ctx: CanvasRenderingContext2D,
  text: string,
  chartRect: ChartRect,
  anchor: Point,
  side: ChartAxisTitleSide,
  fontSizePx: number,
  fontCssFamily: string,
  color: string | null | undefined,
  bold: boolean,
  italic: boolean,
  authoredRotation: number | null | undefined,
  authoredVerticalMode: ChartModel['catAxisTitleVerticalMode'],
  manualLayout: ChartModel['catAxisTitleManualLayout'],
  maxPx: number,
  ptToPx: number,
): void {
  ctx.save();
  ctx.font = `${italic ? 'italic ' : ''}${bold ? 'bold ' : ''}${fontSizePx}px ${fontCssFamily}`;
  ctx.fillStyle = color ? `#${color}` : '#555';
  // Authored breaks: one line per authored line, one font size apart, stacked
  // perpendicular to the text and centred on the anchor.
  const label = manualLayout ? text : authoredTitleText(ctx, text, maxPx);
  const rotation = axisTitleRotationRad(side, authoredRotation, authoredVerticalMode);
  let center = anchor;
  if (manualLayout) {
    const text = { x: 0, y: 0, w: measureAuthoredTextWidth(ctx, label), h: fontSizePx + titleExtraLinesPx(label, fontSizePx) };
    center = manualAxisTitleCentre(manualLayout, chartRect, anchor, text, rotation, fontSizePx, ptToPx);
  }
  ctx.translate(center.x, center.y);
  if (rotation) ctx.rotate(rotation);
  ctx.textAlign = 'center';
  ctx.textBaseline = 'middle';
  fillAuthoredText(ctx, label, 0, 0, fontSizePx);
  ctx.restore();
}

/** Axis-title text elided per authored line (text without breaks is elided
 *  whole, exactly as before). */
function authoredTitleText(ctx: CanvasRenderingContext2D, text: string, maxPx: number): string {
  const lines = authoredTextLines(text);
  return lines.length === 1
    ? elideToWidth(ctx, text, maxPx)
    : lines.map(line => elideToWidth(ctx, line, maxPx)).join('\n');
}

/** Paint 3-D cartesian axis titles through the same authored font/orientation
 * contract as the 2-D families, beside the projected axes. */
export function drawThreeDAxisTitles(
  ctx: CanvasRenderingContext2D,
  chart: ChartModel,
  chartRect: ChartRect,
  plot: ChartRect,
  geometry: ThreeDAxisGeometry,
  pads: ThreeDPlotPads,
  horizontal: boolean,
  ptToPx: number,
): void {
  const extents = primaryAxisTitleExtents(ctx, chart, ptToPx, horizontal);
  for (const axis of ['val', 'cat'] as const) {
    const text = chart[`${axis}AxisTitle`];
    if (!text) continue;
    const below = (axis === 'val') === horizontal;
    const [start, end] = below
      ? [geometry.horizontalStart, geometry.horizontalEnd] : [geometry.verticalStart, geometry.verticalEnd];
    const left = start.x + end.x <= geometry.horizontalStart.x + geometry.horizontalEnd.x;
    drawThreeDAxisTitle(
      ctx, text, chartRect,
      threeDAxisTitleCentre(
        start, end, below ? 'bottom' : left ? 'left' : 'right',
        axis === 'val' ? pads.valueBand : pads.categoryBand, extents[axis], ptToPx,
      ),
      below ? 'horizontal' : 'left',
      axisTitleFontPx(chart[`${axis}AxisTitleFontSizeHpt`], ptToPx),
      chartFontFamily(chart, chart[`${axis}AxisTitleFontFace`], 'major'),
      chart[`${axis}AxisTitleFontColor`],
      chart[`${axis}AxisTitleFontBold`] ?? true, chart[`${axis}AxisTitleFontItalic`] ?? false,
      chart[`${axis}AxisTitleRotation`], chart[`${axis}AxisTitleVerticalMode`],
      chart[`${axis}AxisTitleManualLayout`], below ? plot.w : plot.h, ptToPx,
    );
  }
}

/** Names at the series axis (§21.2.2.175) of a chart with a series on each of its
 * depth slots: standard bars, lines and areas. */
export function seriesAxisNames(chart: ChartModel): string[] {
  return chart.threeD?.seriesAxis && !chart.chartType.startsWith('stacked')
    && (chart.threeD.barGrouping === 'standard' || !chart.chartType.includes('Bar'))
    ? chart.series.map((series, index) => series.name || `Series ${index + 1}`) : [];
}

/** Width of the title of the series axis, which runs horizontally. */
export function seriesAxisTitleWidth(ctx: CanvasRenderingContext2D, chart: ChartModel, ptToPx: number): number {
  const spec = chart.threeD?.seriesAxis;
  if (!spec?.title) return 0;
  ctx.font = chartFontCss(
    axisTitleFontPx(spec.titleFontSizeHpt, ptToPx), chartFontFamily(chart, spec.titleFontFace, 'major'),
    spec.titleFontBold ?? true, spec.titleFontItalic ?? false,
  );
  return measureAuthoredTextWidth(ctx, spec.title);
}

/** Paint `<c:serAx>`. Unlike a legend, this is a projected coordinate axis: its rule and tick anchors use the same
 * model-space depth coordinate as the bar solids. */
export function drawThreeDSeriesAxis(
  ctx: CanvasRenderingContext2D,
  chart: ChartModel,
  chartRect: ChartRect,
  projection: ChartThreeDProjection,
  orientation: 'vertical' | 'horizontal',
  { seriesBand, names }: ThreeDPlotPads,
  ptToPx: number,
): void {
  const spec = chart.threeD?.seriesAxis;
  const count = seriesAxisNames(chart).length;
  if (!spec || spec.hidden || count === 0) return;
  const line = threeDSeriesAxisLine(projection, chart, orientation === 'horizontal');
  const { start, end } = line;
  if (!(Math.hypot(end.x - start.x, end.y - start.y) > 1e-6)) return;

  if (!spec.lineHidden) {
    applyThreeDStroke(ctx, threeDAxisStroke(
      spec.lineColor, spec.lineWidthEmu, spec.lineDash, ptToPx,
    ));
    ctx.beginPath();
    ctx.moveTo(start.x, start.y);
    ctx.lineTo(end.x, end.y);
    ctx.stroke();
  }

  const markSkip = Math.max(1, Math.floor(spec.tickMarkSkip ?? 1));
  const fontPx = chartTextFontSizePx(spec.fontSizeHpt, ptToPx) ?? 9 * ptToPx;
  const box = axisLabelBox(ctx, chart, spec);
  ctx.font = axisLabelFontCss(chart, spec, fontPx);
  ctx.fillStyle = spec.fontColor ? `#${spec.fontColor}` : '#595959';
  if (!spec.lineHidden) {
    for (let boundary = 0; boundary <= count; boundary += markSkip) {
      const authoredDepth = boundary / count;
      projectedAxisTick(
        ctx, spec.majorTickMark ?? 'out', line.at(spec.orientation === 'maxMin' ? 1 - authoredDepth : authoredDepth),
        line.outward, 'major', box && box.ascent * fontPx, ptToPx,
      );
    }
  }
  if (spec.tickLabelPos !== 'none') {
    drawThreeDSeriesNames(ctx, chart, line, names, (index) => {
      const authoredDepth = projection.seriesDepth(index, count, false);
      return spec.orientation === 'maxMin' ? 1 - authoredDepth : authoredDepth;
    }, fontPx, ptToPx);
  }
  ctx.setLineDash([]);

  if (spec.title) {
    const titleFontPx = axisTitleFontPx(spec.titleFontSizeHpt, ptToPx);
    drawThreeDAxisTitle(
      ctx,
      spec.title,
      chartRect,
      threeDAxisTitleCentre(
        start, end, line.side, seriesBand,
        line.outward.y === 0 ? seriesAxisTitleWidth(ctx, chart, ptToPx) : axisTitleFontPx(spec.titleFontSizeHpt, ptToPx),
        ptToPx,
      ),
      'horizontal',
      titleFontPx,
      chartFontFamily(chart, spec.titleFontFace, 'major'),
      spec.titleFontColor,
      spec.titleFontBold ?? true,
      spec.titleFontItalic ?? false,
      spec.titleRotation,
      spec.titleVerticalMode,
      spec.titleManualLayout,
      Math.max(projection.front.w, projection.front.h),
      ptToPx,
    );
  }
}

export function axisPlan(
  chart: ChartModel,
  dataMin: number,
  dataMax: number,
  axisLenPt: number,
  percent: boolean,
  orientation: 'vertical' | 'horizontal',
): NumericValueAxisPlan {
  const factor = percent ? 100 : 1;
  const minorTickMark = chart.valAxisMinorTickMark ?? 'none';
  const options = {
    dataMin,
    dataMax,
    explicitMin: chart.valMin == null ? (percent ? dataMin : null) : chart.valMin * factor,
    explicitMax: chart.valMax == null ? (percent ? dataMax : null) : chart.valMax * factor,
    majorUnit: chart.valAxisMajorUnit == null ? null : chart.valAxisMajorUnit * factor,
    minorUnit: chart.valAxisMinorUnit == null ? null : chart.valAxisMinorUnit * factor,
    axisLenPt,
    axisOrientation: orientation,
    logBase: chart.valAxisLogBase,
    reversed: chart.valAxisOrientation === 'maxMin',
    needMinor: chart.valAxisMinorGridlines === true || minorTickMark !== 'none',
    independentEnds: true,
  } as const;
  return planNumericValueAxis(options);
}

interface ThreeDStroke {
  color: string;
  width: number;
  dash: number[];
}

export interface ThreeDWallGeometry {
  floor: readonly Point[];
  sideWall: readonly Point[];
  backWall: readonly Point[];
  /** Model-space category coordinate used by the visible side wall. */
  sideX: number;
  /** Opposite category coordinate used by the series/depth axis. */
  seriesAxisX: number;
  floorY: number;
  oppositeFloorY: number;
  nearDepth: 0 | 1;
  farDepth: 0 | 1;
}

/** Resolve the three authored CT_Surface faces from the same projected chart
 * cuboid used by bars, grids and axes. Keeping the shared edges identical is
 * what makes the side wall, floor and back-wall separator close as one drawing
 * instead of a collection of screen-space approximations. */
export function threeDWallGeometry(
  projection: ChartThreeDProjection,
): ThreeDWallGeometry {
  const { front } = projection;
  const xMin = front.x;
  const xMax = front.x + front.w;
  const sideX = projection.topology.farX === 'min' ? xMin : xMax;
  const seriesAxisX = threeDSeriesAxisX(projection);
  const floorY = front.y + front.h;
  const oppositeFloorY = front.y;
  const { nearDepth, farDepth } = projection.topology;
  const floorNearMin = projection.project(xMin, floorY, nearDepth);
  const floorNearMax = projection.project(xMax, floorY, nearDepth);
  const floorFarMax = projection.project(xMax, floorY, farDepth);
  const floorFarMin = projection.project(xMin, floorY, farDepth);
  const backTopMin = projection.project(xMin, oppositeFloorY, farDepth);
  const backTopMax = projection.project(xMax, oppositeFloorY, farDepth);
  const sideNearFloor = projection.project(sideX, floorY, nearDepth);
  const sideFarFloor = projection.project(sideX, floorY, farDepth);
  const sideFarTop = projection.project(sideX, oppositeFloorY, farDepth);
  const sideNearTop = projection.project(sideX, oppositeFloorY, nearDepth);
  return {
    floor: [floorNearMin, floorNearMax, floorFarMax, floorFarMin],
    sideWall: [sideNearFloor, sideFarFloor, sideFarTop, sideNearTop],
    backWall: [floorFarMin, floorFarMax, backTopMax, backTopMin],
    sideX,
    seriesAxisX,
    floorY,
    oppositeFloorY,
    nearDepth,
    farDepth,
  };
}

function threeDStroke(
  color: string | null | undefined,
  widthEmu: number | null | undefined,
  dash: string | null | undefined,
  ptToPx: number,
  fallbackColor = 'A6A6A6',
  fallbackWidth = 0.75,
): ThreeDStroke {
  const width = widthEmu != null && Number.isFinite(widthEmu) && widthEmu >= 0
    ? Math.max(0.25, widthEmu / EMU_PER_PT * ptToPx)
    : fallbackWidth * ptToPx;
  return {
    color: `#${color ?? fallbackColor}`,
    width,
    dash: pptxPresetDashArray(dash ?? 'solid', width),
  };
}

function threeDAxisStroke(
  color: string | null | undefined,
  widthEmu: number | null | undefined,
  dash: string | null | undefined,
  ptToPx: number,
): ThreeDStroke {
  const stroke = threeDStroke(color, widthEmu, dash, ptToPx, '898989', 1);
  if (widthEmu == null || !Number.isFinite(widthEmu) || widthEmu < 0) return stroke;
  // `<c:*Ax><c:spPr><a:ln@w>` owns the coordinate-rule width. Keep it in the
  // same projected point scale as the chart instead of applying a device-pixel
  // floor; otherwise zoom changes and a thin authored axis can become thicker
  // than the surrounding CT_Surface rules.
  const authoredWidth = widthEmu / EMU_PER_PT * ptToPx;
  if (!(authoredWidth > 0)) return stroke;
  const width = authoredWidth;
  return { ...stroke, width, dash: pptxPresetDashArray(dash ?? 'solid', width) };
}

function applyThreeDStroke(ctx: CanvasRenderingContext2D, stroke: ThreeDStroke): void {
  ctx.strokeStyle = stroke.color;
  ctx.lineWidth = stroke.width;
  ctx.setLineDash(stroke.dash);
  ctx.lineCap = 'butt';
}

export function walls(
  ctx: CanvasRenderingContext2D,
  chart: ChartModel,
  projection: ChartThreeDProjection,
  axis: NumericValueAxisPlan,
  orientation: 'vertical' | 'horizontal',
  categoryCount: number,
  categoryBetween: boolean,
  categoryReversed: boolean,
  ptToPx: number,
): void {
  const { front } = projection;
  const xMin = front.x;
  const xMax = front.x + front.w;
  const geometry = threeDWallGeometry(projection);
  const {
    sideX: farX, floorY, oppositeFloorY, nearDepth, farDepth,
  } = geometry;
  const axisGeometry = threeDAxisGeometry(
    chart, projection, axis, categoryCount, categoryBetween, categoryReversed, orientation,
  );
  const axisOwnedEdges: Array<readonly [Point, Point]> = [];
  // Linked chart styles may resolve the same color/width fields without a
  // direct axis line. Only a direct `<c:*Ax><c:spPr><a:ln>` owns a coincident
  // CT_Surface perimeter; style-derived axes retain the complete wall frame.
  const categoryAxisPaintAuthored = chart.catAxisLinePaintAuthored === true;
  const valueAxisPaintAuthored = chart.valAxisLinePaintAuthored === true;
  const horizontalAxisVisible = orientation === 'vertical'
    ? categoryAxisPaintAuthored && !chart.catAxisHidden && !chart.catAxisLineHidden
    : valueAxisPaintAuthored && !chart.valAxisHidden && !chart.valAxisLineHidden;
  const verticalAxisVisible = orientation === 'vertical'
    ? valueAxisPaintAuthored && !chart.valAxisHidden && !chart.valAxisLineHidden
    : categoryAxisPaintAuthored && !chart.catAxisHidden && !chart.catAxisLineHidden;
  if (horizontalAxisVisible) {
    axisOwnedEdges.push([axisGeometry.horizontalStart, axisGeometry.horizontalEnd]);
  }
  if (verticalAxisVisible) {
    axisOwnedEdges.push([axisGeometry.verticalStart, axisGeometry.verticalEnd]);
  }
  const seriesAxis = chart.threeD?.seriesAxis;
  const seriesAxisPaintAuthored = seriesAxis?.linePaintAuthored === true;
  if (seriesAxis && !seriesAxis.hidden && !seriesAxis.lineHidden
    && seriesAxisPaintAuthored
    && seriesAxisNames(chart).length > 0) {
    const seriesAxisX = orientation === 'vertical' ? geometry.seriesAxisX : axisGeometry.axisX;
    const seriesAxisY = orientation === 'horizontal'
      ? (floorY === projection.front.y
        ? projection.front.y + projection.front.h : projection.front.y)
      : floorY;
    axisOwnedEdges.push([
      projection.project(seriesAxisX, seriesAxisY, nearDepth),
      projection.project(seriesAxisX, seriesAxisY, farDepth),
    ]);
  }
  const samePoint = (left: Point, right: Point): boolean =>
    Math.hypot(left.x - right.x, left.y - right.y) <= 1e-6;
  const axisOwnsEdge = (start: Point, end: Point): boolean =>
    axisOwnedEdges.some(([axisStart, axisEnd]) =>
      (samePoint(start, axisStart) && samePoint(end, axisEnd))
      || (samePoint(start, axisEnd) && samePoint(end, axisStart))
    );
  const projectedSurfaceFaces = (
    kind: 'floor' | 'sideWall' | 'backWall',
    surface: NonNullable<ChartModel['threeD']>['floor'],
  ) => {
    const slab = planChartThreeDSurfaceGeometry(projection, kind, surface?.thicknessPercent);
    const faces = slab.faces
      .map((scenePoints, faceIndex) => ({ scenePoints, faceIndex }))
      .filter(({ scenePoints }) => slab.thickness === 0 || projection.cameraFacing(scenePoints))
      .map(({ scenePoints, faceIndex }) => ({
        faceIndex,
        scenePoints,
        points: scenePoints.map(point =>
          projection.projectUnbounded(point.x, point.y, point.depth)
        ),
        depth: scenePoints.reduce(
          (sum, point) => sum + projection.cameraDepth(point.x, point.y, point.depth),
          0,
        ) / scenePoints.length,
      }))
      .sort((left, right) => left.depth - right.depth);
    return {
      slab,
      faces,
      visibleFaceIndices: new Set(faces.map(face => face.faceIndex)),
    };
  };
  const floorSurface = projectedSurfaceFaces('floor', chart.threeD?.floor);
  const sideWallSurface = projectedSurfaceFaces('sideWall', chart.threeD?.sideWall);
  const backWallSurface = projectedSurfaceFaces('backWall', chart.threeD?.backWall);
  const floorFaces = floorSurface.faces;
  const sideWallFaces = sideWallSurface.faces;
  const backWallFaces = backWallSurface.faces;
  const drawSurfaceFill = (
    group: ReturnType<typeof projectedSurfaceFaces>,
    surface: NonNullable<ChartModel['threeD']>['floor'],
    role: 'floor' | 'wall',
    kind: 'floor' | 'sideWall' | 'backWall',
  ) => {
    // CT_Surface does not imply a paint when c:spPr/fill is omitted. Excel's
    // classic 3-D default leaves these faces unfilled; only an authored fill
    // creates an opaque wall. The wall/grid rules are painted independently.
    const effective = chartThreeDSurfacePaint(chart, surface, role);
    const faces = group.faces;
    if (!effective.fill || !faces.length) return;
    if (effective.fill.fillType === 'image') {
      const pictureFill = effective.fill;
      const size = chartThreeDSurfacePictureSizePt(group.slab, ptToPx);
      const image = chartImageFillSource(effective.fill,
        size ? chartFillRenderedSize(effective.fill, size.widthPt, size.heightPt) : undefined);
      if (!image) return;
      const project = (point: ThreeDScenePoint): Point =>
        projection.projectUnbounded(point.x, point.y, point.depth);
      paintChartThreeDSurfacePicture(
        ctx, effective.fill, image, surface, kind,
        group.slab, group.faces.map(face => face.faceIndex),
        project, axis.max - axis.min,
        (widthPt, heightPt) => chartImageFillSource(pictureFill, chartFillRenderedSize(pictureFill, widthPt, heightPt)),
        ptToPx,
      );
      return;
    }
    const points = faces.flatMap(face => face.points);
    const minX = Math.min(...points.map(point => point.x));
    const maxX = Math.max(...points.map(point => point.x));
    const minY = Math.min(...points.map(point => point.y));
    const maxY = Math.max(...points.map(point => point.y));
    const fill = effective.fill.fillType === 'solid'
      ? `#${effective.fill.color}`
      : resolveFill(effective.fill, ctx, minX, minY, maxX - minX, maxY - minY);
    if (!fill) return;
    for (const face of faces) {
      if (face.points.length < 3) continue;
      polygon(ctx, face.points);
      ctx.fillStyle = fill;
      ctx.fill();
    }
  };
  drawSurfaceFill(floorSurface, chart.threeD?.floor, 'floor', 'floor');
  drawSurfaceFill(sideWallSurface, chart.threeD?.sideWall, 'wall', 'sideWall');
  drawSurfaceFill(backWallSurface, chart.threeD?.backWall, 'wall', 'backWall');
  const strokeSurfaceGridRule = (
    group: ReturnType<typeof projectedSurfaceFaces>,
    kind: 'floor' | 'sideWall' | 'backWall',
    coordinate: 'x' | 'y',
    fraction: number,
    includeExterior = true,
  ): void => {
    for (const segment of planChartThreeDSurfaceGridSegments(
      group.slab,
      kind,
      coordinate,
      fraction,
    )) {
      if (!includeExterior && segment.faceIndex !== 0) continue;
      if (!group.visibleFaceIndices.has(segment.faceIndex)) continue;
      const [start, end] = segment.scenePoints.map(point =>
        projection.projectUnbounded(point.x, point.y, point.depth)
      );
      ctx.beginPath();
      ctx.moveTo(start.x, start.y);
      ctx.lineTo(end.x, end.y);
      ctx.stroke();
    }
  };
  const drawValueGrid = (
    values: readonly number[],
    stroke: ThreeDStroke,
    authoredSurfaceRule: boolean,
  ) => {
    applyThreeDStroke(ctx, stroke);
    for (const value of values) {
      const fraction = axis.fraction(value);
      if (authoredSurfaceRule) {
        if (orientation === 'horizontal') {
          strokeSurfaceGridRule(floorSurface, 'floor', 'x', fraction);
          strokeSurfaceGridRule(backWallSurface, 'backWall', 'x', fraction);
        } else {
          strokeSurfaceGridRule(sideWallSurface, 'sideWall', 'y', fraction);
          strokeSurfaceGridRule(backWallSurface, 'backWall', 'y', fraction);
        }
        continue;
      }
      if (orientation === 'horizontal') {
        const x = front.x + fraction * front.w;
        const near = projection.project(x, floorY, farDepth);
        const far = projection.project(x, oppositeFloorY, farDepth);
        ctx.beginPath(); ctx.moveTo(near.x, near.y); ctx.lineTo(far.x, far.y); ctx.stroke();
      } else {
        // The same value plane crosses both the visible side wall and the back
        // wall. Leaving out the side segment makes the grid appear to change
        // direction at the wall boundary even though the scene is projective.
        const y = front.y + front.h - fraction * front.h;
        const sideNear = projection.project(farX, y, nearDepth);
        const sideFar = projection.project(farX, y, farDepth);
        const backEnd = projection.project(farX === xMin ? xMax : xMin, y, farDepth);
        ctx.beginPath(); ctx.moveTo(sideNear.x, sideNear.y); ctx.lineTo(sideFar.x, sideFar.y); ctx.stroke();
        ctx.beginPath(); ctx.moveTo(sideFar.x, sideFar.y); ctx.lineTo(backEnd.x, backEnd.y); ctx.stroke();
      }
    }
  };
  if (chart.valAxisMinorGridlines === true) {
    drawValueGrid(axis.minorTicks, threeDStroke(
      chart.valAxisMinorGridlineColor,
      chart.valAxisMinorGridlineWidthEmu,
      chart.valAxisMinorGridlineDash,
      ptToPx,
      'D9D9D9',
      0.5,
    ), true);
  }
  // CT_ValAx/majorGridlines is an optional element, not an on-by-default
  // property. Its absence therefore contributes no value-grid geometry. This
  // mirrors the 2-D axis path and prevents synthetic back-wall rules from
  // appearing in 3-D charts that author only the axis line.
  if (chart.valAxisMajorGridlines === true) {
    drawValueGrid(axis.majorTicks, threeDStroke(
      chart.valAxisGridlineColor,
      chart.valAxisGridlineWidthEmu,
      chart.valAxisGridlineDash,
      ptToPx,
      '898989',
      1,
    ), true);
  }
  // CT_CatAx/majorGridlines is optional. Only an authored element contributes
  // category-grid geometry; omission must not synthesize depth rays. Authored
  // rules continue across visible thick surface faces.
  const strokeCategorySurfaceGrid = (
    fractions: readonly number[],
    stroke: ThreeDStroke,
  ): void => {
    applyThreeDStroke(ctx, stroke);
    for (const fraction of fractions) {
      if (orientation === 'vertical') {
        strokeSurfaceGridRule(floorSurface, 'floor', 'x', fraction);
        strokeSurfaceGridRule(backWallSurface, 'backWall', 'x', fraction);
      } else {
        strokeSurfaceGridRule(sideWallSurface, 'sideWall', 'y', fraction);
        strokeSurfaceGridRule(backWallSurface, 'backWall', 'y', fraction);
      }
    }
  };
  if (chart.catAxisMinorGridlines === true) {
    strokeCategorySurfaceGrid(
      categoryMinorGridlineFractions(categoryCount, categoryBetween),
      threeDStroke(
        chart.catAxisMinorGridlineColor,
        chart.catAxisMinorGridlineWidthEmu,
        chart.catAxisMinorGridlineDash,
        ptToPx,
        'E0E0E0',
        0.5,
      ),
    );
  }
  if (chart.catAxisMajorGridlines === true) {
    strokeCategorySurfaceGrid(
      categoryGridlineFractions(categoryCount, categoryBetween),
      threeDStroke(
        chart.catAxisGridlineColor,
        chart.catAxisGridlineWidthEmu,
        chart.catAxisGridlineDash,
        ptToPx,
        'E0E0E0',
        0.5,
      ),
    );
  }
  const strokeSurface = (
    faces: readonly { points: readonly Point[] }[],
    surface: NonNullable<ChartModel['threeD']>['floor'],
    role: 'floor' | 'wall',
  ) => {
    if (!faces.length) return;
    const effective = chartThreeDSurfacePaint(chart, surface, role);
    if (effective.line === null) return;
    const linePaint = effective.line ?? { fillType: 'solid' as const, color: '898989' };
    const points = faces.flatMap(face => face.points);
    const minX = Math.min(...points.map(point => point.x));
    const maxX = Math.max(...points.map(point => point.x));
    const minY = Math.min(...points.map(point => point.y));
    const maxY = Math.max(...points.map(point => point.y));
    const line = linePaint.fillType === 'solid'
      ? `#${linePaint.color}`
      : resolveFill(linePaint, ctx, minX, minY, maxX - minX, maxY - minY);
    if (!line) return;
    const width = effective.lineWidthEmu != null
      ? Math.max(0.25, effective.lineWidthEmu / EMU_PER_PT * ptToPx)
      : ptToPx;
    ctx.strokeStyle = line;
    ctx.lineWidth = width;
    ctx.setLineDash(drawingmlLineDashArray(
      effective.lineCustomDash,
      effective.lineDash,
      width,
      effective.lineCap,
    ));
    ctx.lineCap = effective.lineCap === 'rnd'
      ? 'round' : effective.lineCap === 'sq' ? 'square' : 'butt';
    ctx.lineJoin = canvasLineJoin(effective.lineJoin);
    for (const face of faces) {
      if (face.points.length < 2) continue;
      const edges = face.points.map((point, index) => ({
        start: point,
        end: face.points[(index + 1) % face.points.length],
      }));
      if (edges.some(edge => axisOwnsEdge(edge.start, edge.end))) {
        // A visible axis and a CT_Surface perimeter can describe the same
        // projected cuboid edge with different authored paints. Office gives
        // the coordinate axis visual ownership; painting both produces the
        // gray halo seen around a thinner black axis. Retain every independent
        // surface edge and omit only the exactly coincident segment.
        for (const edge of edges) {
          if (axisOwnsEdge(edge.start, edge.end)) continue;
          ctx.beginPath();
          ctx.moveTo(edge.start.x, edge.start.y);
          ctx.lineTo(edge.end.x, edge.end.y);
          ctx.stroke();
        }
        continue;
      }
      ctx.beginPath();
      ctx.moveTo(face.points[0].x, face.points[0].y);
      for (let index = 1; index < face.points.length; index++) {
        ctx.lineTo(face.points[index].x, face.points[index].y);
      }
      ctx.lineTo(face.points[0].x, face.points[0].y);
      ctx.closePath();
      ctx.stroke();
    }
  };
  // Paint each CT_Surface perimeter in chart order. The back wall is last, so
  // its authored rule owns the shared floor/back separator without drawing an
  // extra synthetic line. This also restores the complete side-wall outline.
  strokeSurface(floorFaces, chart.threeD?.floor, 'floor');
  strokeSurface(sideWallFaces, chart.threeD?.sideWall, 'wall');
  strokeSurface(backWallFaces, chart.threeD?.backWall, 'wall');
  ctx.setLineDash([]);
}

/** Front scene axes are an overlay, not part of the back-wall paint. Repaint
 * them after data faces so a near cuboid cannot erase the coordinate frame. */
export function frontAxes(
  ctx: CanvasRenderingContext2D,
  chart: ChartModel,
  projection: ChartThreeDProjection,
  axis: NumericValueAxisPlan,
  categoryCount: number,
  categoryBetween: boolean,
  categoryReversed: boolean,
  ptToPx: number,
  orientation: 'vertical' | 'horizontal',
): void {
  const geometry = threeDAxisGeometry(
    chart, projection, axis, categoryCount, categoryBetween, categoryReversed, orientation,
  );
  const drawHorizontal = orientation === 'vertical'
    ? !chart.catAxisHidden && !chart.catAxisLineHidden
    : !chart.valAxisHidden && !chart.valAxisLineHidden;
  const drawVertical = orientation === 'vertical'
    ? !chart.valAxisHidden && !chart.valAxisLineHidden
    : !chart.catAxisHidden && !chart.catAxisLineHidden;
  if (drawHorizontal) {
    applyThreeDStroke(ctx, threeDAxisStroke(
      orientation === 'vertical' ? chart.catAxisLineColor : chart.valAxisLineColor,
      orientation === 'vertical' ? chart.catAxisLineWidthEmu : chart.valAxisLineWidthEmu,
      orientation === 'vertical' ? chart.catAxisLineDash : chart.valAxisLineDash,
      ptToPx,
    ));
    ctx.beginPath();
    ctx.moveTo(geometry.horizontalStart.x, geometry.horizontalStart.y);
    ctx.lineTo(geometry.horizontalEnd.x, geometry.horizontalEnd.y);
    ctx.stroke();
  }
  if (drawVertical) {
    applyThreeDStroke(ctx, threeDAxisStroke(
      orientation === 'vertical' ? chart.valAxisLineColor : chart.catAxisLineColor,
      orientation === 'vertical' ? chart.valAxisLineWidthEmu : chart.catAxisLineWidthEmu,
      orientation === 'vertical' ? chart.valAxisLineDash : chart.catAxisLineDash,
      ptToPx,
    ));
    ctx.beginPath();
    ctx.moveTo(geometry.verticalStart.x, geometry.verticalStart.y);
    ctx.lineTo(geometry.verticalEnd.x, geometry.verticalEnd.y);
    ctx.stroke();
  }
  ctx.setLineDash([]);
}

export interface ThreeDAxisGeometry {
  axisX: number;
  axisY: number;
  /** Depth of the horizontal axis, the near one, and of the vertical axis. */
  depth: number;
  verticalDepth: number;
  horizontalStart: Point;
  horizontalEnd: Point;
  verticalStart: Point;
  verticalEnd: Point;
}

/** Resolve authored axis crossing in model space before projection.
 *
 * `catAxisCrosses*` locates the category-axis rule on the numeric value axis;
 * `valAxisCrosses*` locates the value-axis rule on the category axis. Keeping
 * this choice in model space makes axis rules, ticks and labels share the same
 * homogeneous camera instead of moving a projected line after the fact.
 */
export function threeDAxisGeometry(
  chart: ChartModel,
  projection: ChartThreeDProjection,
  axis: NumericValueAxisPlan,
  categoryCount: number,
  categoryBetween: boolean,
  categoryReversed: boolean,
  orientation: 'vertical' | 'horizontal',
): ThreeDAxisGeometry {
  const { front } = projection;
  const clampFraction = (value: number): number => Math.max(0, Math.min(1, value));
  const firstCategoryX = categoryReversed && orientation === 'vertical' ? front.x + front.w : front.x;
  const topologyY = front.y + front.h;

  const numericCrossFraction = (): number => {
    if (chart.catAxisCrossesAt != null && Number.isFinite(chart.catAxisCrossesAt)) {
      // Percent-stacked render geometry uses the internal -100..100 scale,
      // while OOXML authors crossesAt in the underlying 0..1 value domain.
      const authored = chart.chartType.endsWith('Pct')
        ? chart.catAxisCrossesAt * 100
        : chart.catAxisCrossesAt;
      return clampFraction(axis.fraction(authored));
    }
    const crosses = chart.catAxisCrosses ?? 'autoZero';
    if (crosses === 'min') return clampFraction(axis.fraction(axis.min));
    if (crosses === 'max') return clampFraction(axis.fraction(axis.max));
    return clampFraction(axis.fraction(0));
  };
  const categoryCrossFraction = (): number | null => {
    const explicit = chart.valAxisCrossesAt;
    if (explicit != null && Number.isFinite(explicit)) {
      // Category-axis crossesAt is one-based in classic chart markup. A value
      // of 1 selects the first category position; clamp malformed/public-model
      // values before they enter camera geometry.
      return categoryPositionFraction(
        explicit - 1, categoryCount, categoryBetween, categoryReversed,
      );
    }
    const crosses = chart.valAxisCrosses;
    if (crosses !== 'min' && crosses !== 'max') return null;
    const fraction = crosses === 'max' ? 1 : 0;
    return categoryReversed ? 1 - fraction : fraction;
  };

  const numericFraction = numericCrossFraction();
  const categoryFraction = categoryCrossFraction();
  const axisX = orientation === 'horizontal'
    ? front.x + numericFraction * front.w
    : categoryFraction == null ? firstCategoryX : front.x + categoryFraction * front.w;
  const axisY = orientation === 'vertical'
    ? front.y + front.h - numericFraction * front.h
    : categoryFraction == null ? (catAxisReversed(chart) ? front.y : topologyY) : front.y + categoryFraction * front.h;
  return {
    axisX,
    axisY: threeDFloorEdgeY(projection, chart, axisY),
    ...threeDAxisEdges(projection, axisX, threeDFloorEdgeY(projection, chart, axisY)),
  };
}

/** The axes at two model coordinates, each at the outer edge of the box: the
 *  horizontal one is the near one at the bottom and the far one at the top. */
export function threeDAxisEdges(projection: ChartThreeDProjection, axisX: number, axisY: number) {
  const { front, topology: { nearDepth, farDepth } } = projection;
  const depth = axisY <= front.y ? farDepth : nearDepth;
  const verticalDepth = threeDVerticalAxisDepth(projection, axisX);
  return {
    depth,
    verticalDepth,
    horizontalStart: projection.project(front.x, axisY, depth),
    horizontalEnd: projection.project(front.x + front.w, axisY, depth),
    verticalStart: projection.project(axisX, front.y + front.h, verticalDepth),
    verticalEnd: projection.project(axisX, front.y, verticalDepth),
  };
}

export function cartesianAxisTicks(
  ctx: CanvasRenderingContext2D,
  chart: ChartModel,
  projection: ChartThreeDProjection,
  axis: NumericValueAxisPlan,
  categoryCount: number,
  categoryBetween: boolean,
  categoryReversed: boolean,
  orientation: 'vertical' | 'horizontal',
  valuePx: number,
  categoryPx: number,
  ptToPx: number,
): void {
  const { front } = projection;
  const geometry = threeDAxisGeometry(
    chart, projection, axis, categoryCount, categoryBetween, categoryReversed, orientation,
  );
  const { axisX, axisY, depth, verticalDepth } = geometry;
  const center = projection.project(front.x + front.w / 2, front.y + front.h / 2, 0.5);
  const outward = {
    horizontal: screenAnnotationOutward(
      geometry.horizontalStart, geometry.horizontalEnd, center,
      threeDAxisSteep(geometry.horizontalStart, geometry.horizontalEnd) ? 'horizontal' : 'vertical',
    ),
    vertical: screenAnnotationOutward(geometry.verticalStart, geometry.verticalEnd, center, 'horizontal'),
  };
  const valueMinorTickMark = chart.valAxisMinorTickMark ?? 'none';
  if (!chart.valAxisHidden && !chart.valAxisLineHidden) {
    applyThreeDStroke(ctx, threeDAxisStroke(
      chart.valAxisLineColor, chart.valAxisLineWidthEmu, chart.valAxisLineDash,
      ptToPx,
    ));
    const valueAnchor = (value: number) => orientation === 'horizontal'
      ? projection.project(front.x + axis.fraction(value) * front.w, axisY, depth)
      : projection.project(axisX, front.y + front.h - axis.fraction(value) * front.h, verticalDepth);
    const valueOutward = orientation === 'horizontal' ? outward.horizontal : outward.vertical;
    const ascent = axisLabelAscentPx(ctx, chart, 'val', valuePx);
    for (const value of axis.majorTicks) {
      projectedAxisTick(
        ctx, chart.valAxisMajorTickMark, valueAnchor(value), valueOutward, 'major', ascent, ptToPx,
      );
    }
    for (const value of axis.minorTicks) {
      projectedAxisTick(
        ctx, valueMinorTickMark, valueAnchor(value), valueOutward, 'minor', ascent, ptToPx,
      );
    }
  }
  if (!chart.catAxisHidden && !chart.catAxisLineHidden) {
    applyThreeDStroke(ctx, threeDAxisStroke(
      chart.catAxisLineColor, chart.catAxisLineWidthEmu, chart.catAxisLineDash,
      ptToPx,
    ));
    const categoryOutward = orientation === 'vertical' ? outward.horizontal : outward.vertical;
    const ascent = axisLabelAscentPx(ctx, chart, 'cat', categoryPx);
    const tickSkip = Math.max(1, Math.floor(chart.catAxisTickMarkSkip ?? 1));
    const drawCategoryTick = (fraction: number, level: 'major' | 'minor'): void => projectedAxisTick(
      ctx, level === 'major' ? chart.catAxisMajorTickMark : chart.catAxisMinorTickMark,
      orientation === 'vertical'
        ? projection.project(front.x + fraction * front.w, axisY, depth)
        : projection.project(axisX, front.y + fraction * front.h, verticalDepth),
      categoryOutward, level, ascent, ptToPx,
    );
    const boundaries = categoryGridlineFractions(categoryCount, categoryBetween);
    for (let index = 0; index < boundaries.length; index += tickSkip) {
      drawCategoryTick(categoryReversed ? 1 - boundaries[index] : boundaries[index], 'major');
    }
    const minorUnit = chart.catAxisMinorUnit;
    if (chart.catAxisMinorTickMark && chart.catAxisMinorTickMark !== 'none'
      && minorUnit != null && Number.isFinite(minorUnit) && minorUnit > 0) {
      const majorUnit = chart.catAxisMajorUnit != null
        && Number.isFinite(chart.catAxisMajorUnit) && chart.catAxisMajorUnit > 0
        ? chart.catAxisMajorUnit
        : tickSkip;
      const boundedMinorCount = Math.min(512, Math.ceil(categoryCount / minorUnit));
      for (let index = 1; index < boundedMinorCount; index++) {
        const categoryPosition = index * minorUnit;
        if (!(categoryPosition < categoryCount)) break;
        if (Math.abs(categoryPosition / majorUnit - Math.round(categoryPosition / majorUnit)) < 1e-9) continue;
        drawCategoryTick(categoryPositionFraction(
          categoryPosition, categoryCount, categoryBetween, categoryReversed,
        ), 'minor');
      }
    }
  }
  ctx.setLineDash([]);
}
