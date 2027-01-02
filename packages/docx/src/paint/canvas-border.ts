import {
  crispOffset,
  docxBorderDashArray,
  doubleRailGeometry,
} from '@silurus/ooxml-core';
import type {
  BorderSegment, JoinedTableRulesLayout, Matrix2DData, TableRuleRailEnd, TextDecorationLayout,
} from '../layout/types.js';
import {
  inverseMapAffinePoint,
  inverseMapAffineVector,
  mapAffinePoint,
  scaleAffine,
} from './affine.js';
import type { CanvasPaintContext } from './types.js';

type CompoundBand = Readonly<{ offsetDev: number; widthDev: number }>;

type CompoundBorder = Pick<BorderSegment, 'authoredStyle' | 'widthPt' | 'compoundLinesPt'>;

/** The device pixels of a line or gap, one at least. One that is wider than the
 * thinnest of its border rounds half a pixel up also where a page scaled to
 * whole CSS pixels leaves it a little short (1.5 pt on A4 at 595 px is 1.4993),
 * so that it does not become as thin as the others. */
const wholeDev = (sizeDev: number, thinnestDev: number): number =>
  Math.max(1, Math.round(sizeDev > thinnestDev ? sizeDev + 0.01 : sizeDev));

/** ECMA-376 §17.18.2 names the ordered thin/thick rails and gap class.
 * Layout gives the lines of a paragraph border (`compoundLinesPt`); elsewhere
 * the token supplies relative band weights. Device-pixel flooring keeps every
 * authored rail and gap visible at small zoom levels. */
function compoundBorderBands(
  border: CompoundBorder,
  scaleDev: number,
): Readonly<{ bands: readonly CompoundBand[]; spanDev: number }> | null {
  const { authoredStyle, widthPt, compoundLinesPt } = border;
  if (compoundLinesPt) {
    const thinnestDev = Math.min(...compoundLinesPt) * scaleDev;
    let cursorDev = 0;
    const bands: CompoundBand[] = [];
    for (const [index, partPt] of compoundLinesPt.entries()) {
      const partDev = wholeDev(partPt * scaleDev, thinnestDev);
      if (index % 2 === 0) bands.push({ offsetDev: cursorDev, widthDev: partDev });
      cursorDev += partDev;
    }
    return { bands, spanDev: cursorDev };
  }
  const triple = authoredStyle === 'triple';
  const match = /^(thinThick|thickThin|thinThickThin)(Small|Medium|Large)Gap$/.exec(authoredStyle);
  if (!triple && !match) return null;
  const railWeights = triple ? [1, 1, 1]
    : match?.[1] === 'thinThick' ? [1, 2]
      : match?.[1] === 'thickThin' ? [2, 1]
        : [1, 2, 1];
  const gapWeight = triple || match?.[2] === 'Small' ? 1
    : match?.[2] === 'Medium' ? 2 : 3;
  const totalWeight = railWeights.reduce((sum, weight) => sum + weight, 0)
    + gapWeight * (railWeights.length - 1);
  const unitDev = widthPt * scaleDev / totalWeight;
  const railsDev = railWeights.map((weight) => wholeDev(unitDev * weight, unitDev));
  const gapDev = wholeDev(unitDev * gapWeight, unitDev);
  let cursorDev = 0;
  const bands = railsDev.map((railDev, index) => {
    const band = { offsetDev: cursorDev, widthDev: railDev };
    cursorDev += railDev + (index < railsDev.length - 1 ? gapDev : 0);
    return band;
  });
  return { bands, spanDev: cursorDev };
}

/** Paint the retained lines of joined table rules, each end covering the line
 * of the crossing rule it turns into. */
export function paintJoinedTableRules(
  { border, rails }: JoinedTableRulesLayout,
  context: CanvasPaintContext,
): boolean {
  const pointToCss = context.pointToCss ?? scaleAffine(context.scale);
  // A rotated or skewed table has no device rows and columns to round to; its
  // rules are then painted one by one.
  if (pointToCss.b !== 0 || pointToCss.c !== 0 || pointToCss.a <= 0 || pointToCss.d <= 0) return false;
  const { ctx, dpr } = context;
  const x = { scaleDev: pointToCss.a * dpr, originDev: pointToCss.e * dpr };
  const y = { scaleDev: pointToCss.d * dpr, originDev: pointToCss.f * dpr };
  const bandsOf = (scaleDev: number): readonly CompoundBand[] | null => {
    if (border.style === 'compound') return compoundBorderBands(border, scaleDev)?.bands ?? null;
    const { railDev, gapDev } = doubleRailGeometry(border.widthPt * scaleDev / dpr, dpr);
    return [{ offsetDev: 0, widthDev: railDev }, { offsetDev: railDev + gapDev, widthDev: railDev }];
  };
  // A horizontal rule is as thick as the y scale makes it.
  const rowBands = bandsOf(y.scaleDev);
  const columnBands = bandsOf(x.scaleDev);
  if (!rowBands || !columnBands) return false;
  const span = (
    bands: readonly CompoundBand[], centreDev: number, rail: number, isMirrored: boolean,
  ): Readonly<{ lowDev: number; highDev: number }> => {
    const last = bands.at(-1)!;
    const spanDev = last.offsetDev + last.widthDev;
    const band = bands[isMirrored ? bands.length - 1 - rail : rail]!;
    const offsetDev = isMirrored ? spanDev - band.offsetDev - band.widthDev : band.offsetDev;
    const lowDev = Math.round(centreDev - spanDev / 2) + offsetDev;
    return { lowDev, highDev: lowDev + band.widthDev };
  };
  ctx.fillStyle = border.color;
  for (const rail of rails) {
    const [along, across] = rail.horizontal ? [x, y] : [y, x];
    const [ownBands, crossingBands] = rail.horizontal ? [rowBands, columnBands] : [columnBands, rowBands];
    const own = span(ownBands, rail.acrossPt * across.scaleDev + across.originDev, rail.rail, rail.mirrored === true);
    const endDev = (end: TableRuleRailEnd, side: 'lowDev' | 'highDev'): number => {
      const dev = end.pt * along.scaleDev + along.originDev;
      return end.rail === undefined ? Math.round(dev)
        : span(crossingBands, dev, end.rail, end.mirrored === true)[side];
    };
    const startDev = endDev(rail.start, 'lowDev');
    const lengthDev = endDev(rail.end, 'highDev') - startDev;
    if (lengthDev <= 0) continue;
    const alongPt = (startDev - along.originDev) / along.scaleDev;
    const acrossPt = (own.lowDev - across.originDev) / across.scaleDev;
    const lengthPt = lengthDev / along.scaleDev;
    const thicknessPt = (own.highDev - own.lowDev) / across.scaleDev;
    if (rail.horizontal) ctx.fillRect(alongPt, acrossPt, lengthPt, thicknessPt);
    else ctx.fillRect(acrossPt, alongPt, thicknessPt, lengthPt);
  }
  ctx.setLineDash([]);
  return true;
}

/** Logical CSS width whose raster footprint is exactly one device pixel. */
export function oneDevicePixelCssWidth(
  context: Pick<CanvasPaintContext, 'dpr'>,
): number {
  return 1 / context.dpr;
}

/** Device-space interval of one rail across its edge, low < high. */
type RailSpan = Readonly<{ lowDev: number; highDev: number }>;

const paragraphEdgeIsHorizontal = (edge: BorderSegment['edge']): boolean =>
  edge === 'top' || edge === 'bottom' || edge === 'between';

/** A flow top/between/bottom paragraph border paints its double or compound
 * pattern across the whole band its layout reserves. */
function paragraphBandSegment(border: BorderSegment): BorderSegment {
  return border.paragraphBandPt !== undefined && border.paragraphBandPt > border.widthPt
    ? { ...border, widthPt: border.paragraphBandPt }
    : border;
}

/** The rails of an axis-aligned paragraph border in device space, ascending
 * across the edge. Double and compound rails use exactly the snapped geometry
 * of `paintStrokeSegment` (`doubleRailGeometry` / `compoundBorderBands`, each
 * band at least one device pixel). A continuous single rule is one stroke of
 * at least one device pixel, crisp-snapped as `paintStrokeSegment` strokes it. */
function paragraphBorderRails(
  border: BorderSegment,
  acrossCss: number,
  scale: number,
  context: CanvasPaintContext,
): readonly RailSpan[] | null {
  const { dpr } = context;
  const thicknessCss = border.widthPt * scale;
  if (border.style === 'double') {
    const { railDev, gapDev, spanDev } = doubleRailGeometry(thicknessCss, dpr);
    const startDev = Math.round(acrossCss * dpr - spanDev / 2);
    return [
      { lowDev: startDev, highDev: startDev + railDev },
      { lowDev: startDev + railDev + gapDev, highDev: startDev + spanDev },
    ];
  }
  if (border.style === 'compound') {
    const compound = compoundBorderBands(border, scale * dpr);
    if (!compound) return null;
    const startDev = Math.round(acrossCss * dpr - compound.spanDev / 2);
    return compound.bands.map((band) => ({
      lowDev: startDev + band.offsetDev,
      highDev: startDev + band.offsetDev + band.widthDev,
    }));
  }
  if (border.style === 'solid' && !border.wave) {
    // The same minimum as paintStrokeSegment: one device pixel in context CSS.
    const widthCss = Math.max(border.widthPt, oneDevicePixelCssWidth(context) / context.scale) * scale;
    const centreDev = (acrossCss + crispOffset(acrossCss, widthCss, dpr)) * dpr;
    return [{ lowDev: centreDev - widthCss * dpr / 2, highDev: centreDev + widthCss * dpr / 2 }];
  }
  return null;
}

/** Paint the borders of one paragraph box. Without a double or compound edge,
 * or under a transform that is not an axis-aligned scale, each edge paints on
 * its own (a flow double/compound edge still fills its reserved band).
 * Otherwise double and compound edges paint as rails joined at the corners:
 * counting rails from the outside of the box, a rail ends at the outer edge of
 * the corresponding rail of the adjacent side (or that side's outermost rail
 * when the rail counts differ), so outer rails meet outer rails and every gap
 * stays open, as in a closed table frame. A between rule ends at the inner
 * edge of the side rails. Single edges keep their stroke and only give their
 * extent to the join. */
export function paintParagraphBorders(
  borders: readonly BorderSegment[],
  context: CanvasPaintContext,
): void {
  const minimumCssWidthPx = oneDevicePixelCssWidth(context);
  const pointToCss = context.pointToCss ?? scaleAffine(context.scale);
  const axisAligned = pointToCss.b === 0 && pointToCss.c === 0 && pointToCss.a > 0 && pointToCss.d > 0;
  const joined = axisAligned && borders.some((border) => border.edge !== undefined
    && (border.style === 'double' || border.style === 'compound'));
  if (!joined) {
    // Layout already ends the horizontal rules at the outer edge of the sides.
    for (const border of borders) paintStrokeSegment(paragraphBandSegment(border), context, minimumCssWidthPx);
    return;
  }
  type Edge = Readonly<{
    border: BorderSegment;
    horizontal: boolean;
    rails: readonly RailSpan[] | null;
    fromCss: Readonly<{ xPt: number; yPt: number }>;
    toCss: Readonly<{ xPt: number; yPt: number }>;
  }>;
  const edges = borders.map((retained): Edge => {
    const border = paragraphBandSegment(retained);
    const horizontal = paragraphEdgeIsHorizontal(border.edge);
    const fromCss = mapAffinePoint(pointToCss, border.from);
    const toCss = mapAffinePoint(pointToCss, border.to);
    const straight = horizontal ? border.from.yPt === border.to.yPt : border.from.xPt === border.to.xPt;
    const rails = straight && border.edge !== undefined
      ? paragraphBorderRails(
          border,
          horizontal ? fromCss.yPt : fromCss.xPt,
          horizontal ? pointToCss.d : pointToCss.a,
          context,
        )
      : null;
    return { border, horizontal, rails, fromCss, toCss };
  });
  const railsOf = (edge: BorderSegment['edge']): readonly RailSpan[] | undefined =>
    edges.find((candidate) => candidate.border.edge === edge)?.rails ?? undefined;
  const left = railsOf('left');
  const right = railsOf('right');
  const top = railsOf('top');
  const bottom = railsOf('bottom');
  const { dpr } = context;
  for (const edge of edges) {
    const { border, horizontal, rails } = edge;
    if (!rails || (border.style !== 'double' && border.style !== 'compound')) {
      paintStrokeSegment(border, context, minimumCssWidthPx);
      continue;
    }
    // Start/end adjacent sides; the far side's rails count from the high end.
    const before = horizontal ? (border.edge === 'between' ? undefined : left) : top;
    const after = horizontal ? (border.edge === 'between' ? undefined : right) : bottom;
    const startCss = horizontal ? Math.min(edge.fromCss.xPt, edge.toCss.xPt) : Math.min(edge.fromCss.yPt, edge.toCss.yPt);
    const endCss = horizontal ? Math.max(edge.fromCss.xPt, edge.toCss.xPt) : Math.max(edge.fromCss.yPt, edge.toCss.yPt);
    const outsideAtHigh = border.edge === 'bottom' || border.edge === 'right';
    context.ctx.fillStyle = border.color;
    rails.forEach((rail, index) => {
      const fromOutside = outsideAtHigh ? rails.length - 1 - index : index;
      const corresponding = (adjacent: readonly RailSpan[]): number =>
        adjacent.length === rails.length ? fromOutside : 0;
      let startDev = startCss * dpr;
      let endDev = endCss * dpr;
      if (border.edge === 'between') {
        if (left) startDev = left[left.length - 1]!.highDev;
        if (right) endDev = right[0]!.lowDev;
      } else {
        if (before) startDev = before[corresponding(before)]!.lowDev;
        if (after) endDev = after[after.length - 1 - corresponding(after)]!.highDev;
      }
      if (!(endDev > startDev)) return;
      if (horizontal) {
        fillFinalCssRect(context, pointToCss, startDev / dpr, rail.lowDev / dpr,
          (endDev - startDev) / dpr, (rail.highDev - rail.lowDev) / dpr);
      } else {
        fillFinalCssRect(context, pointToCss, rail.lowDev / dpr, startDev / dpr,
          (rail.highDev - rail.lowDev) / dpr, (endDev - startDev) / dpr);
      }
    });
    context.ctx.setLineDash([]);
  }
}

/** Fill a rectangle given in final CSS space through the current local transform. */
function fillFinalCssRect(
  context: CanvasPaintContext,
  pointToCss: Matrix2DData,
  x: number,
  y: number,
  width: number,
  height: number,
): void {
  const corners = [
    { xPt: x, yPt: y }, { xPt: x + width, yPt: y },
    { xPt: x, yPt: y + height }, { xPt: x + width, yPt: y + height },
  ].map((point) => inverseMapAffinePoint(pointToCss, point));
  if (corners.some((point) => point === null)) return;
  const local = corners.filter((point): point is { xPt: number; yPt: number } => point !== null);
  const xs = local.map((point) => point.xPt);
  const ys = local.map((point) => point.yPt);
  context.ctx.fillRect(Math.min(...xs), Math.min(...ys), Math.max(...xs) - Math.min(...xs), Math.max(...ys) - Math.min(...ys));
}

const MAX_PARAGRAPH_WAVE_VERTICES = 4096;

function canvasWaveExtent(context: CanvasPaintContext, horizontal: boolean): readonly [number, number] {
  const { ctx } = context;
  const transform = ctx.getTransform?.();
  if (!ctx.canvas || !transform) return [-Infinity, Infinity];
  const { width, height } = ctx.canvas;
  // Inverse-transform the backing-store rectangle. Its local bounding box
  // is conservative under rotation and shear, and Canvas still clips ink.
  const corners = [
    { xPt: 0, yPt: 0 }, { xPt: width, yPt: 0 },
    { xPt: 0, yPt: height }, { xPt: width, yPt: height },
  ].map((point) => inverseMapAffinePoint(transform, point));
  const axis = corners.map((point) => horizontal ? point?.xPt : point?.yPt);
  if (!axis.every((pt): pt is number => pt !== undefined && Number.isFinite(pt))) return [-Infinity, Infinity];
  return [Math.min(...axis), Math.max(...axis)];
}

/** A paragraph wave border (`BorderSegment.wave`): `rows` zigzags stacked
 * across a band centred on the axis-aligned segment, each filling its row
 * with a hairline that crosses the row once per row height along the
 * segment, starting from the band's outer (top or left) side. */
function paintParagraphWave(
  from: Readonly<{ xPt: number; yPt: number }>,
  to: Readonly<{ xPt: number; yPt: number }>,
  wave: NonNullable<BorderSegment['wave']>,
  hairlinePt: number,
  context: CanvasPaintContext,
): void {
  const { ctx } = context;
  const horizontal = from.yPt === to.yPt;
  const startPt = horizontal ? Math.min(from.xPt, to.xPt) : Math.min(from.yPt, to.yPt);
  const endPt = horizontal ? Math.max(from.xPt, to.xPt) : Math.max(from.yPt, to.yPt);
  const centrePt = horizontal ? from.yPt : from.xPt;
  const rowPt = wave.bandPt / wave.rows;
  if (!(rowPt > 0) || endPt <= startPt) return;
  const [visibleStartPt, visibleEndPt] = canvasWaveExtent(context, horizontal);
  // Leave the last turn outside the surface so a generated endpoint cannot
  // change the join of a visible vertex.
  const overscanPt = rowPt + hairlinePt;
  const clippedStartPt = Math.max(startPt, visibleStartPt - overscanPt);
  const clippedEndPt = Math.min(endPt, visibleEndPt + overscanPt);
  if (!(clippedEndPt > clippedStartPt)) return;
  const lengthPt = clippedEndPt - clippedStartPt;
  const amplitudePt = Math.max(0, rowPt - hairlinePt) / 2;
  ctx.lineWidth = hairlinePt;
  ctx.setLineDash([]);
  ctx.beginPath();
  if (!(wave.rows * (Math.ceil(lengthPt / rowPt) + 2) <= MAX_PARAGRAPH_WAVE_VERTICES)) {
    // A huge surface or a zoomed-out transform can still show too many
    // periods. Keep the rule visible with one stroke at the band centre.
    ctx.moveTo(horizontal ? clippedStartPt : centrePt, horizontal ? centrePt : clippedStartPt);
    ctx.lineTo(horizontal ? clippedEndPt : centrePt, horizontal ? centrePt : clippedEndPt);
    ctx.stroke();
    return;
  }
  const periodPt = 2 * rowPt;
  // Reduce both coordinates first so subtracting a huge origin cannot erase
  // the fractional phase at the visible edge.
  const phaseDeltaPt = (clippedStartPt % periodPt - startPt % periodPt) % periodPt;
  const startPhasePt = phaseDeltaPt < 0 ? phaseDeltaPt + periodPt : phaseDeltaPt;
  const firstTurnPt = rowPt - startPhasePt % rowPt;
  const steps = Math.max(0, Math.ceil((lengthPt - firstTurnPt) / rowPt)) + 1;
  for (let row = 0; row < wave.rows; row++) {
    const rowCentrePt = centrePt - wave.bandPt / 2 + rowPt * (row + 0.5);
    for (let step = 0; step <= steps; step++) {
      const offsetPt = step === 0 ? 0 : Math.min(lengthPt, firstTurnPt + (step - 1) * rowPt);
      const alongPt = step === steps ? clippedEndPt : clippedStartPt + offsetPt;
      const phase = ((startPhasePt + offsetPt) / rowPt) % 2;
      const acrossPt = rowCentrePt - amplitudePt + 2 * amplitudePt * Math.min(phase, 2 - phase);
      const x = horizontal ? alongPt : acrossPt;
      const y = horizontal ? acrossPt : alongPt;
      if (step === 0) ctx.moveTo(x, y);
      else ctx.lineTo(x, y);
    }
  }
  ctx.save();
  (ctx as unknown as { lineJoin: CanvasLineJoin }).lineJoin = 'bevel';
  ctx.stroke();
  ctx.restore();
}

/** Paint one already-resolved point-space rule; layout owns every conflict and path. */
export function paintStrokeSegment(
  retainedSegment: BorderSegment | TextDecorationLayout,
  context: CanvasPaintContext,
  minimumCssWidthPx = 0,
): void {
  const minimumWidthPt = minimumCssWidthPx / context.scale;
  const segment = minimumWidthPt > retainedSegment.widthPt
    ? {
        ...retainedSegment,
        widthPt: minimumWidthPt,
        ...(typeof retainedSegment.authoredStyle === 'string' ? {
          dashPatternPt: Object.freeze(
            docxBorderDashArray(retainedSegment.authoredStyle, minimumWidthPt),
          ),
        } : {}),
      }
    : retainedSegment;
  const { ctx } = context;
  ctx.strokeStyle = segment.color;
  ctx.lineWidth = segment.widthPt;
  ctx.setLineDash('dashPatternPt' in segment && segment.dashPatternPt
    ? [...segment.dashPatternPt]
    : []);
  ctx.beginPath();
  const path = 'path' in segment && segment.path?.length ? segment.path : [segment.from, segment.to];
  const axisAligned = path.length === 2
    && (path[0]!.xPt === path[1]!.xPt || path[0]!.yPt === path[1]!.yPt);
  const horizontal = axisAligned && path[0]!.yPt === path[1]!.yPt;
  const vertical = axisAligned && path[0]!.xPt === path[1]!.xPt;
  const pointToCss = context.pointToCss ?? scaleAffine(context.scale);
  const finalPath = path.map((point) => mapAffinePoint(pointToCss, point));
  const localDx = axisAligned ? path[1]!.xPt - path[0]!.xPt : 0;
  const localDy = axisAligned ? path[1]!.yPt - path[0]!.yPt : 0;
  const finalDx = pointToCss.a * localDx + pointToCss.c * localDy;
  const finalDy = pointToCss.b * localDx + pointToCss.d * localDy;
  const finalHorizontal = axisAligned && finalDy === 0;
  const finalVertical = axisAligned && finalDx === 0;
  const normalScale = horizontal
    ? Math.hypot(pointToCss.c, pointToCss.d)
    : vertical ? Math.hypot(pointToCss.a, pointToCss.b) : 0;
  const wave = 'wave' in segment ? segment.wave : undefined;
  if (wave && axisAligned) {
    paintParagraphWave(path[0]!, path[1]!, wave, Math.max(wave.hairlinePt, minimumWidthPt), context);
    return;
  }
  const compound = segment.style === 'compound' && axisAligned && normalScale > 0
    ? compoundBorderBands(segment, normalScale * context.dpr)
    : null;
  if (compound) {
    ctx.fillStyle = segment.color;
    const fillFinalRect = (x: number, y: number, width: number, height: number): void => {
      const corners = [
        { xPt: x, yPt: y }, { xPt: x + width, yPt: y },
        { xPt: x, yPt: y + height }, { xPt: x + width, yPt: y + height },
      ].map((point) => inverseMapAffinePoint(pointToCss, point));
      if (corners.some((point) => point === null)) return;
      const local = corners.filter((point): point is { xPt: number; yPt: number } => point !== null);
      const xs = local.map((point) => point.xPt);
      const ys = local.map((point) => point.yPt);
      ctx.fillRect(Math.min(...xs), Math.min(...ys), Math.max(...xs) - Math.min(...xs), Math.max(...ys) - Math.min(...ys));
    };
    const startDev = Math.round(
      (finalHorizontal ? finalPath[0]!.yPt : finalPath[0]!.xPt) * context.dpr
        - compound.spanDev / 2,
    );
    for (const band of compound.bands) {
      const bandStartCss = (startDev + band.offsetDev) / context.dpr;
      const bandWidthCss = band.widthDev / context.dpr;
      if (finalHorizontal) {
        const x = Math.min(finalPath[0]!.xPt, finalPath[1]!.xPt);
        fillFinalRect(x, bandStartCss, Math.abs(finalDx), bandWidthCss);
      } else if (finalVertical) {
        const y = Math.min(finalPath[0]!.yPt, finalPath[1]!.yPt);
        fillFinalRect(bandStartCss, y, bandWidthCss, Math.abs(finalDy));
      } else {
        const offsetPt = (band.offsetDev - compound.spanDev / 2) / context.dpr / normalScale;
        const widthPt = band.widthDev / context.dpr / normalScale;
        if (horizontal) {
          ctx.fillRect(Math.min(path[0]!.xPt, path[1]!.xPt), path[0]!.yPt + offsetPt,
            Math.abs(path[1]!.xPt - path[0]!.xPt), widthPt);
        } else {
          ctx.fillRect(path[0]!.xPt + offsetPt, Math.min(path[0]!.yPt, path[1]!.yPt),
            widthPt, Math.abs(path[1]!.yPt - path[0]!.yPt));
        }
      }
    }
    ctx.setLineDash([]);
    return;
  }
  if (segment.style === 'double' && axisAligned && normalScale > 0) {
    ctx.fillStyle = segment.color;
    if (finalHorizontal || finalVertical) {
      const fillFinalRect = (x: number, y: number, width: number, height: number): void => {
        const corners = [
          { xPt: x, yPt: y },
          { xPt: x + width, yPt: y },
          { xPt: x, yPt: y + height },
          { xPt: x + width, yPt: y + height },
        ].map((point) => inverseMapAffinePoint(pointToCss, point));
        if (corners.some((point) => point === null)) return;
        const local = corners.filter((point): point is { xPt: number; yPt: number } => point !== null);
        const xs = local.map((point) => point.xPt);
        const ys = local.map((point) => point.yPt);
        ctx.fillRect(
          Math.min(...xs), Math.min(...ys),
          Math.max(...xs) - Math.min(...xs),
          Math.max(...ys) - Math.min(...ys),
        );
      };
      const { railDev, gapDev, spanDev } = doubleRailGeometry(
        segment.widthPt * normalScale,
        context.dpr,
      );
      const railCss = railDev / context.dpr;
      // Snapping must happen after the full affine transform. Mapping a snapped
      // device-space rectangle back to local coordinates preserves that result
      // without presenting a partial object as a Canvas context.
      if (finalHorizontal) {
        const startDev = Math.round(finalPath[0]!.yPt * context.dpr - spanDev / 2);
        const x = Math.min(finalPath[0]!.xPt, finalPath[1]!.xPt);
        const width = Math.abs(finalPath[1]!.xPt - finalPath[0]!.xPt);
        fillFinalRect(x, startDev / context.dpr, width, railCss);
        fillFinalRect(x, (startDev + railDev + gapDev) / context.dpr, width, railCss);
      } else {
        const startDev = Math.round(finalPath[0]!.xPt * context.dpr - spanDev / 2);
        const y = Math.min(finalPath[0]!.yPt, finalPath[1]!.yPt);
        const height = Math.abs(finalPath[1]!.yPt - finalPath[0]!.yPt);
        fillFinalRect(startDev / context.dpr, y, railCss, height);
        fillFinalRect((startDev + railDev + gapDev) / context.dpr, y, railCss, height);
      }
    } else {
      // A general affine has no device row/column to snap against, but the two
      // authored rails still retain their point-space separation.
      const { railDev, gapDev, spanDev } = doubleRailGeometry(
        segment.widthPt * normalScale,
        context.dpr,
      );
      const railPt = railDev / context.dpr / normalScale;
      const gapPt = gapDev / context.dpr / normalScale;
      const spanPt = spanDev / context.dpr / normalScale;
      if (horizontal) {
        const x = Math.min(path[0]!.xPt, path[1]!.xPt);
        const width = Math.abs(path[1]!.xPt - path[0]!.xPt);
        ctx.fillRect(x, path[0]!.yPt - spanPt / 2, width, railPt);
        ctx.fillRect(x, path[0]!.yPt - spanPt / 2 + railPt + gapPt, width, railPt);
      } else {
        const y = Math.min(path[0]!.yPt, path[1]!.yPt);
        const height = Math.abs(path[1]!.yPt - path[0]!.yPt);
        ctx.fillRect(path[0]!.xPt - spanPt / 2, y, railPt, height);
        ctx.fillRect(path[0]!.xPt - spanPt / 2 + railPt + gapPt, y, railPt, height);
      }
    }
    ctx.setLineDash([]);
    return;
  }
  if (segment.style === 'double' && !axisAligned && path.length === 2) {
    // A diagonal double border (ECMA-376 §17.4.73/§17.4.79 cell diagonals)
    // keeps the same rail/gap geometry as an axis-aligned double rail, offset
    // along the segment normal; there is no device row/column to snap to.
    const dx = path[1]!.xPt - path[0]!.xPt;
    const dy = path[1]!.yPt - path[0]!.yPt;
    const length = Math.hypot(dx, dy);
    const normal = length > 0 ? { xPt: -dy / length, yPt: dx / length } : null;
    const scale = normal
      ? Math.hypot(
        pointToCss.a * normal.xPt + pointToCss.c * normal.yPt,
        pointToCss.b * normal.xPt + pointToCss.d * normal.yPt,
      )
      : 0;
    if (normal && scale > 0) {
      const { railDev, gapDev } = doubleRailGeometry(segment.widthPt * scale, context.dpr);
      const railPt = railDev / context.dpr / scale;
      const offsetPt = (railDev + gapDev) / context.dpr / scale / 2;
      ctx.lineWidth = railPt;
      for (const side of [-1, 1]) {
        ctx.beginPath();
        ctx.moveTo(path[0]!.xPt + normal.xPt * offsetPt * side, path[0]!.yPt + normal.yPt * offsetPt * side);
        ctx.lineTo(path[1]!.xPt + normal.xPt * offsetPt * side, path[1]!.yPt + normal.yPt * offsetPt * side);
        ctx.stroke();
      }
      ctx.setLineDash([]);
      return;
    }
  }
  const cssOffset = finalVertical && normalScale > 0
    ? { xPt: crispOffset(finalPath[0]!.xPt, segment.widthPt * normalScale, context.dpr), yPt: 0 }
    : finalHorizontal && normalScale > 0
      ? { xPt: 0, yPt: crispOffset(finalPath[0]!.yPt, segment.widthPt * normalScale, context.dpr) }
      : { xPt: 0, yPt: 0 };
  const localOffset = inverseMapAffineVector(pointToCss, cssOffset) ?? { xPt: 0, yPt: 0 };
  const first = path[0]!;
  ctx.moveTo(first.xPt + localOffset.xPt, first.yPt + localOffset.yPt);
  for (const point of path.slice(1)) {
    ctx.lineTo(point.xPt + localOffset.xPt, point.yPt + localOffset.yPt);
  }
  // Layout bounds generated wavy paths by their vertices plus half the stroke
  // width. Canvas' default miter protrudes beyond that envelope at zig-zag
  // peaks, so retain a bevel join for the generated waveform and keep paint
  // exactly inside the acquired point-space bound.
  const boundedWaveJoin = segment.style === 'wavy' && path.length > 2;
  if (boundedWaveJoin) {
    ctx.save();
    (ctx as unknown as { lineJoin: CanvasLineJoin }).lineJoin = 'bevel';
  }
  ctx.stroke();
  if (boundedWaveJoin) ctx.restore();
  ctx.setLineDash([]);
}
