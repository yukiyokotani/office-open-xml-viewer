// Geometry of a resolved anchor: resizing, physical projection, and the moves
// that keep it clear of other drawings.
import type { AnchorFrameResult, AnchorReferenceFramesInput } from './anchor-frame.js';
import { wordPreservesLowerLayerSameParagraphComposition } from './anchor-compatibility.js';
import { resolveFloatPlacement, type FloatPlacementParticipant } from './floats.js';
import { transformPoint, transformRect, transformRectEdges } from './coordinate-space.js';
import { inverseMapAffinePoint } from './affine.js';
import { uprightDrawingMovePt, type UprightBlockPageIndex } from './upright-block-index.js';
import type {
  DrawingMLCollisionEntryPt,
  LayoutRect,
  Matrix2DData,
  PointPt,
  SourceRef,
} from './types.js';

export function rectanglePolygon(rect: LayoutRect): readonly PointPt[] {
  return [
    { xPt: rect.xPt, yPt: rect.yPt },
    { xPt: rect.xPt + rect.widthPt, yPt: rect.yPt },
    { xPt: rect.xPt + rect.widthPt, yPt: rect.yPt + rect.heightPt },
    { xPt: rect.xPt, yPt: rect.yPt + rect.heightPt },
  ];
}

function resizeDerivedAnchorRect(
  derived: LayoutRect,
  authored: LayoutRect,
  effective: LayoutRect,
): LayoutRect {
  const leftPt = authored.xPt - derived.xPt;
  const topPt = authored.yPt - derived.yPt;
  const rightPt = derived.xPt + derived.widthPt - authored.xPt - authored.widthPt;
  const bottomPt = derived.yPt + derived.heightPt - authored.yPt - authored.heightPt;
  return {
    xPt: effective.xPt - leftPt,
    yPt: effective.yPt - topPt,
    widthPt: Math.max(0, effective.widthPt + leftPt + rightPt),
    heightPt: Math.max(0, effective.heightPt + topPt + bottomPt),
  };
}

/** Keep DrawingML commands in an upright physical, drawing-local frame and map
 * them into the logical page with the section coordinate space's canonical
 * inverse around the anchor's retained centre. Shape geometry and owned text
 * then share one orientation for both vertical-rl and vertical-lr sections. */
export function uprightPhysicalDrawingTransform(
  rect: LayoutRect,
  physicalToLogical: Matrix2DData,
): Matrix2DData {
  return {
    a: physicalToLogical.a,
    b: physicalToLogical.b,
    c: physicalToLogical.c,
    d: physicalToLogical.d,
    e: rect.xPt + rect.widthPt / 2,
    f: rect.yPt + rect.heightPt / 2,
  };
}

export function logicalRectToUprightDrawingLocal(
  rect: LayoutRect,
  transform: Matrix2DData,
): LayoutRect {
  const corners = [
    inverseMapAffinePoint(transform, rect),
    inverseMapAffinePoint(transform, {
      xPt: rect.xPt + rect.widthPt,
      yPt: rect.yPt,
    }),
    inverseMapAffinePoint(transform, {
      xPt: rect.xPt,
      yPt: rect.yPt + rect.heightPt,
    }),
    inverseMapAffinePoint(transform, {
      xPt: rect.xPt + rect.widthPt,
      yPt: rect.yPt + rect.heightPt,
    }),
  ];
  if (corners.some((point) => point === null)) {
    throw new Error('Upright drawing transform must be invertible');
  }
  const points = corners as readonly import('./types.js').PointPt[];
  const xPt = Math.min(...points.map((point) => point.xPt));
  const yPt = Math.min(...points.map((point) => point.yPt));
  return {
    xPt,
    yPt,
    widthPt: Math.max(...points.map((point) => point.xPt)) - xPt,
    heightPt: Math.max(...points.map((point) => point.yPt)) - yPt,
  };
}

export function uprightDrawingLocalRectToLogical(
  rect: LayoutRect,
  transform: Matrix2DData,
): LayoutRect {
  return transformRect(transform, rect);
}

/** Project a complete upright DrawingML anchor result into section-logical
 * coordinates through the section writing mode's canonical affine inverse. */
export function projectPhysicalAnchorResult(
  result: Extract<AnchorFrameResult, { status: 'resolved' }>,
  physicalToLogical: Matrix2DData,
): Extract<AnchorFrameResult, { status: 'resolved' }> {
  const projectEdges = (edges: Readonly<{
    topPt: number; rightPt: number; bottomPt: number; leftPt: number;
  }>) => {
    const projected = transformRectEdges(physicalToLogical, {
      top: edges.topPt,
      right: edges.rightPt,
      bottom: edges.bottomPt,
      left: edges.leftPt,
    });
    return {
      topPt: projected.top,
      rightPt: projected.right,
      bottomPt: projected.bottom,
      leftPt: projected.left,
    };
  };
  return {
    ...result,
    // `resolveAnchorFrame` reports diagnostics in the physical wp:positionH/V
    // axes. The retained vertical-page frame swaps those axes, so ownership and
    // reference-frame diagnostics must travel with the geometry they describe.
    axes: {
      horizontal: result.axes.vertical,
      vertical: result.axes.horizontal,
    },
    geometry: {
      ...result.geometry,
      objectFrame: transformRect(physicalToLogical, result.geometry.objectFrame),
      inkBounds: transformRect(physicalToLogical, result.geometry.inkBounds),
      wrapBounds: result.geometry.wrapBounds
        ? transformRect(physicalToLogical, result.geometry.wrapBounds)
        : null,
      size: {
        horizontal: result.geometry.size.vertical,
        vertical: result.geometry.size.horizontal,
      },
      parentEffectExtent: projectEdges(result.geometry.parentEffectExtent),
      wrap: {
        ...result.geometry.wrap,
        distances: projectEdges(result.geometry.wrap.distances),
        distanceSources: transformRectEdges(
          physicalToLogical,
          result.geometry.wrap.distanceSources,
        ),
        effectExtent: projectEdges(result.geometry.wrap.effectExtent),
        ...(result.geometry.wrap.polygon ? {
          polygon: {
            ...result.geometry.wrap.polygon,
            points: result.geometry.wrap.polygon.points.map((point) =>
              transformPoint(physicalToLogical, point)),
          },
        } : {}),
      },
    },
  };
}

/** The stories whose drawings `word-wrapping-float-page-bottom-rise` measures. */
export const PAGE_FLOW_STORIES: ReadonlySet<SourceRef['story']> = new Set(['body', 'header', 'footer']);

export function resizeResolvedAnchorGeometry(
  result: Extract<AnchorFrameResult, { status: 'resolved' }>,
  effectiveObjectFrame: LayoutRect,
): Extract<AnchorFrameResult, { status: 'resolved' }> {
  const authored = result.geometry.objectFrame;
  if (
    authored.xPt === effectiveObjectFrame.xPt
    && authored.yPt === effectiveObjectFrame.yPt
    && authored.widthPt === effectiveObjectFrame.widthPt
    && authored.heightPt === effectiveObjectFrame.heightPt
  ) return result;
  const scaleX = authored.widthPt === 0 ? 1 : effectiveObjectFrame.widthPt / authored.widthPt;
  const scaleY = authored.heightPt === 0 ? 1 : effectiveObjectFrame.heightPt / authored.heightPt;
  const polygon = result.geometry.wrap.polygon;
  return {
    ...result,
    geometry: {
      ...result.geometry,
      objectFrame: effectiveObjectFrame,
      inkBounds: resizeDerivedAnchorRect(result.geometry.inkBounds, authored, effectiveObjectFrame),
      wrapBounds: result.geometry.wrapBounds
        ? resizeDerivedAnchorRect(result.geometry.wrapBounds, authored, effectiveObjectFrame)
        : null,
      wrap: {
        ...result.geometry.wrap,
        polygon: polygon ? {
          ...polygon,
          points: polygon.points.map((point) => ({
            xPt: effectiveObjectFrame.xPt + (point.xPt - authored.xPt) * scaleX,
            yPt: effectiveObjectFrame.yPt + (point.yPt - authored.yPt) * scaleY,
          })),
        } : null,
      },
    },
  };
}


const TEXT_REFERENCE_FRAMES: ReadonlySet<string> = new Set(['column', 'character', 'paragraph', 'line']);

/** word-page-anchor-region-registration: whether a drawing of a horizontal
 * page is placed from the page or its margins on both axes. */
export function isPlacedFromPage(result: AnchorFrameResult): boolean {
  return result.status === 'resolved' && [result.axes.horizontal, result.axes.vertical].every((axis) =>
    axis.status === 'resolved' && !TEXT_REFERENCE_FRAMES.has(axis.referenceFrame));
}

/** `frames` with other side margins (word-page-anchor-region-registration). */
export function withSideMargins<Frames extends Pick<AnchorReferenceFramesInput, 'page' | 'margin'>>(
  frames: Frames,
  { marginLeft, marginRight }: Readonly<{ marginLeft: number; marginRight: number }>,
): Frames {
  return frames.page && frames.margin ? {
    ...frames,
    margin: { ...frames.margin, xPt: marginLeft, widthPt: Math.max(0, frames.page.widthPt - marginLeft - marginRight) },
  } : frames;
}

export function anchorAxisOwnership(
  result: Extract<AnchorFrameResult, { status: 'resolved' }>,
  axis: 'horizontal' | 'vertical',
  layoutInCell = false,
): 'page' | 'host' {
  const diagnostic = result.axes[axis];
  if (diagnostic.status !== 'resolved') return 'host';
  // ECMA-376 Part 1 §20.4.2.3: a layoutInCell object is positioned in the
  // existing cell. Cell acquisition resolves both axes in that local content
  // band, so the coordinates must travel with the host when the retained table
  // is placed on the page.
  if (layoutInCell) return 'host';
  // A projected vertical-page result carries the physical positionH
  // diagnostic on its logical block axis. There the `column` frame starts at
  // the anchor paragraph's block-start edge (verticalSectionReferenceFrames),
  // so that axis follows the host.
  if (diagnostic.referenceFrame === 'column' && diagnostic.axis !== axis) return 'host';
  return diagnostic.referenceFrame === 'paragraph'
    || diagnostic.referenceFrame === 'line'
    || diagnostic.referenceFrame === 'character'
    ? 'host'
    : 'page';
}

/**
 * How far an anchored drawing resolved at `rect` moves for what it may not
 * cover: the drawings it collides with (ECMA-376 §20.4.2.3, `allowOverlap`
 * false) and, for a wrapped drawing where upright block tables are in place
 * (`uprightTables`), those tables. The paragraph's own acquisition and the
 * page-start prescan of a page-positioned drawing both place it with this,
 * so the exclusion registered when the page starts is where the drawing
 * lies.
 *
 * `word-vertical-section-upright-block-table`: the tables and the drawings
 * are cleared in one search (uprightDrawingMovePt), so clearing one never
 * leaves the drawing over the other. Where no place it tries is on the
 * page, the drawing takes its place among the drawings alone, as where no
 * table is, if that place is on the page, and otherwise keeps its position:
 * no move takes a drawing off its page. `clearOfTables`: the search moved
 * it.
 */
export function anchorObstacleMove(input: Readonly<{
  occurrenceId: string;
  /** The drawing's frame and text exclusion as resolved. */
  rect: LayoutRect;
  exclusionBounds: LayoutRect;
  /** The drawings it may not cover (anchorCollisionBlockers). `near`, when
   * given, returns those of them that can meet a rectangle, so the search
   * reads only the drawings near its current place. */
  blockers: () => readonly FloatPlacementParticipant[];
  near?: (current: LayoutRect) => readonly LayoutRect[];
  /** The inline end of the drawing's page or cell, and the block end of its page. */
  inlineEndPt: number;
  blockEndPt: number;
  uprightTables?: Readonly<{
    index: UprightBlockPageIndex | undefined; planned?: readonly LayoutRect[]; clearancePt: number;
  }>;
}>): Readonly<{ xPt: number; yPt: number; clearOfTables: boolean }> {
  const { occurrenceId, rect } = input;
  if (input.uprightTables) {
    const move = uprightDrawingMovePt(
      input.uprightTables.index, Number.POSITIVE_INFINITY, rect,
      {
        inlineEndPt: input.inlineEndPt, blockEndPt: input.blockEndPt,
        tableClearancePt: input.uprightTables.clearancePt,
      },
      input.uprightTables.planned, input.near ?? input.blockers().map((blocker) => blocker.bounds),
    );
    if (move) return { ...move, clearOfTables: move.xPt !== 0 || move.yPt !== 0 };
  }
  const none = { xPt: 0, yPt: 0, clearOfTables: false };
  const blockers = input.blockers();
  if (blockers.length === 0) return none;
  const { displacement } = resolveFloatPlacement({
    moving: {
      occurrenceId,
      kind: 'drawingml',
      paragraphId: 1,
      bounds: rect,
      exclusionBounds: input.exclusionBounds,
    },
    blockers,
    avoidance: { kind: 'drawingml-normative' },
    rightBoundaryPt: input.inlineEndPt,
  });
  // Where upright tables are in place, a place among the drawings alone is
  // taken only on the page; past its end the drawing keeps its position.
  if (input.uprightTables && (rect.xPt + displacement.xPt + rect.widthPt > input.inlineEndPt
    || rect.yPt + displacement.yPt + rect.heightPt > input.blockEndPt)) return none;
  return { xPt: displacement.xPt, yPt: displacement.yPt, clearOfTables: false };
}

/** The drawings an anchored drawing may not cover, among those accepted
 * before it (`externalCollisions`, of other paragraphs, and
 * `sameParagraphCollisions`). None for a drawing that may overlap. */
export function anchorCollisionBlockers(input: Readonly<{
  occurrenceId: string;
  allowOverlap: boolean;
  relativeHeight: number;
  /** Whether its block axis follows the page or its host (anchorAxisOwnership). */
  verticalOwnership: 'page' | 'host';
  externalCollisions: readonly DrawingMLCollisionEntryPt[];
  sameParagraphCollisions: readonly DrawingMLCollisionEntryPt[];
}>): FloatPlacementParticipant[] {
  if (input.allowOverlap) return [];
  // ECMA-376 §20.4.2.3: object collision is independent of text wrapping.
  // A drawing that may overlap keeps its resolved position; one that may
  // not is displaced for every object accepted before it. The objects of
  // its own paragraph are blockers except under
  // `word-lower-layer-same-paragraph-anchor-composition`.
  const sameParagraphBlockers = input.sameParagraphCollisions.filter((entry) =>
    !wordPreservesLowerLayerSameParagraphComposition(
      input.verticalOwnership,
      input.relativeHeight,
      entry.relativeHeight,
    ));
  return [...input.externalCollisions, ...sameParagraphBlockers]
    .filter((entry) => entry.occurrenceId !== input.occurrenceId)
    .map((entry) => ({
      occurrenceId: entry.occurrenceId,
      kind: 'drawingml',
      paragraphId: 0,
      bounds: entry.bounds,
      exclusionBounds: entry.bounds,
    }));
}
