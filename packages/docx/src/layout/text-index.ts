import { authoredLocationsOfLayout, type AuthoredLocations, type AuthoredRunPart } from './authored-locations.js';
import { sourceOwnedTextPlacements, type SourceOwnedTextGeometry } from './text-source-ownership.js';
import { storyPagePositionedAnchors } from './story-page-anchors.js';
import {
  composeAffine,
  inverseMapAffinePoint,
  mapAffinePoint,
  quarterTurnAffine,
  translationAffine,
} from './affine.js';
import { sourceKey } from './source-key.js';
import type { ClusterBox } from './visual-cluster-geometry.js';
import { lineFrameTransform } from './line-frame.js';
import { resourcePlacementOutline } from './resource-outline.js';
import { tableCellBlockPlacement } from './table-cell-placement.js';
import type {
  DocumentLayout,
  DrawingLayout,
  LayoutPage,
  LayoutRect,
  Matrix2DData,
  PageLayerRoot,
  PagePaintDrawingEntry,
  PaintNode,
  ParagraphLayout,
  ParagraphPlacement,
  PointPt,
  RasterPaintOccurrence,
  ResourcePlacement,
  SourceRef,
  TableLayout,
  TextBoxLayout,
  UprightResourceOrientation,
} from './types.js';

/** Inline content of a line that is not text (a tab, an inline picture,
 * chart, equation or drawing): the box it occupies, addressed by its source
 * run like the text around it. */
export interface InlineContentGeometry {
  readonly inlineContent: 'tab' | 'object';
  readonly bounds: LayoutRect;
  readonly sourceRunIndex?: number;
  readonly pointToPage: Matrix2DData;
  readonly clips: readonly ElementClipGeometry[];
  readonly source: ParagraphLayout['source'];
  readonly paragraphId?: string;
}

export interface TextRunGeometry {
  readonly placement: SourceOwnedTextGeometry;
  /** Where each cluster of the run is painted, from `placement.bounds.xPt`,
   * by offset in its text (visual-cluster-geometry.ts). */
  readonly clusterBoxes: readonly ClusterBox[];
  readonly pointToPage: Matrix2DData;
  /** Every ancestor paint clip of the run, outermost first, in its retained
   * local space (turned clips included): overlays clip with them. */
  readonly clips: readonly ElementClipGeometry[];
  /** Canonical structural source of the owning paragraph. */
  readonly source: ParagraphLayout['source'];
  /** Source `w14:paraId` of the owning paragraph, when authored. */
  readonly paragraphId?: string;
  /** The paragraph began on an earlier page or in an earlier column. */
  readonly continues?: true;
}

/** `Geometry` with its place in the document as written, which may have no
 * such paragraph or run (authored-locations.ts). */
type Authored<Geometry> = Omit<Geometry, 'source'> & Readonly<{ source?: ParagraphLayout['source'] }>;

/** A painted line of any story, in physical page points. */
export interface LineGeometry {
  readonly line: ParagraphLayout['lines'][number];
  readonly pointToPage: Matrix2DData;
  readonly clips: readonly ElementClipGeometry[];
  /** The page root that holds the line, and its own transform to the page. */
  readonly rootNodeId: string;
  readonly rootPointToPage: Matrix2DData;
}

/** Retained rectangular Canvas clip in the coordinate space where it is applied. */
export interface ElementClipGeometry {
  readonly bounds: LayoutRect;
  readonly pointToPage: Matrix2DData;
  /** A clip that is a union of rectangles (a VML text box's textboxrect
   * regions), in the space of `bounds`, which is their bounding box. */
  readonly rects?: readonly LayoutRect[];
}

/** Retained DrawingML occurrence projected into physical page points. */
export interface DrawingGeometry {
  readonly drawing: DrawingLayout;
  readonly textBoxes: readonly TextBoxLayout[];
  readonly pointToPage: Matrix2DData;
  /** Ancestor paint clips, in their retained local coordinate spaces. */
  readonly clips: readonly ElementClipGeometry[];
  /** Index of the page paint entry that owns this occurrence. */
  readonly paintOrderIndex: number;
  /** Stable tie-breaker for inline drawings inside the same paint entry. */
  readonly sourceOrder: number;
}

/** Inline image/chart occurrence projected into physical page points. */
export interface InlineResourceGeometry {
  readonly placement: ResourcePlacement & Readonly<{ resourceKind: 'image' | 'chart' }>;
  readonly source: SourceRef;
  readonly pointToPage: Matrix2DData;
  /** Ancestor paint clips, in their retained local coordinate spaces. */
  readonly clips: readonly ElementClipGeometry[];
  /** Index of the page paint entry that owns the paragraph occurrence. */
  readonly paintOrderIndex: number;
  /** Stable tie-breaker within the owning paint entry. */
  readonly sourceOrder: number;
}

export type ElementGeometry = DrawingGeometry | InlineResourceGeometry;

interface ProjectionContext {
  readonly collectTextRuns: boolean;
  readonly collectTextRunSources: boolean;
  readonly collectCompletedParagraphSources: boolean;
  readonly collectDrawings: boolean;
  readonly collectLines?: boolean;
  readonly collectRasterPaintOccurrences: boolean;
  readonly drawingEntries: ReadonlyMap<string, PagePaintDrawingEntry>;
  readonly rootPointToPage: ReadonlyMap<string, Matrix2DData>;
  readonly rootPaintOrder: ReadonlyMap<string, number>;
  readonly drawingPaintOrder: ReadonlyMap<string, number>;
  readonly emittedTextBoxes: Set<string>;
  readonly emittedDrawings: Set<string>;
  /** Drawings already indexed in their text box's host frame. */
  readonly hostFrameDrawings: Set<string>;
  readonly runs: (TextRunGeometry | InlineContentGeometry)[];
  readonly sourceRuns: Map<string, Set<number>>;
  /** The runs of `sourceRuns` that hold text (no tab or inline object). */
  readonly sourceTextRuns: Map<string, Set<number>>;
  readonly completedParagraphSources: Set<string>;
  /** Of a layout whose locations are translated (authored-locations.ts). */
  readonly locations?: AuthoredLocations;
  /** The source range that the page holds of each run which is made of
   * several runs of the document, by joinedTextKey. A paragraph's ranges go
   * on from page to page. */
  readonly joinedText: Map<string, { start: number; end: number }>;
  readonly drawings: DrawingGeometry[];
  readonly lines: LineGeometry[];
  readonly inlineResources: InlineResourceGeometry[];
  readonly rasterPaintOccurrences: RasterPaintOccurrence[];
  readonly emittedRasterDrawings: Set<string>;
  drawingSourceOrder: number;
}

interface NodeProjection {
  readonly pointToPage: Matrix2DData;
  readonly layoutTranslationPt: PointPt;
  readonly rootNodeId: string;
  readonly paintOrderIndex: number;
  readonly clips: readonly ElementClipGeometry[];
  readonly textBoxVerticalMode?: NonNullable<TextBoxLayout['verticalMode']>;
  /** Projected inside a line's retained frame; nested stories do not apply
   * their own (paint/types.ts CanvasPaintContext.lineFramed). */
  readonly lineFramed?: true;
  /** WORD_CELL_CONTENT_CLIP: the clip of the cell owning this paragraph. It
   * applies to the paragraph's text and inline content, not to its VML
   * pictures, anchored drawings or nested tables, as paint applies it. */
  readonly cellContentClip?: ElementClipGeometry;
}

const IDENTITY_AFFINE = Object.freeze({
  a: 1, b: 0, c: 0, d: 1, e: 0, f: 0,
}) satisfies Matrix2DData;

const EMPTY_CLIPS = Object.freeze([]) satisfies readonly ElementClipGeometry[];

const CLOCKWISE_QUARTER_TURN = quarterTurnAffine(1);
const COUNTER_CLOCKWISE_QUARTER_TURN = quarterTurnAffine(-1);
const TRANSPOSE: Matrix2DData = Object.freeze({ a: 0, b: 1, c: 1, d: 0, e: 0, f: 0 });

function appendRasterPaintOccurrence(
  context: ProjectionContext,
  resourceKey: string,
  resourceKind: 'image' | 'chart' | 'picture-bullet',
  bounds: LayoutRect,
  pointToPage: Matrix2DData,
  options: Readonly<{
    orientation?: UprightResourceOrientation;
    textBoxVerticalMode?: NonNullable<TextBoxLayout['verticalMode']>;
  }> = {},
): void {
  if (!context.collectRasterPaintOccurrences) return;
  let matrix = pointToPage;
  let localWidthPt = bounds.widthPt;
  let localHeightPt = bounds.heightPt;
  if (options.textBoxVerticalMode) {
    matrix = composeAffine(
      matrix,
      options.textBoxVerticalMode === 'vert270'
        ? CLOCKWISE_QUARTER_TURN
        : COUNTER_CLOCKWISE_QUARTER_TURN,
    );
    [localWidthPt, localHeightPt] = [localHeightPt, localWidthPt];
  }
  if (options.orientation !== undefined) {
    // The retained local turn inverts the owner section's quarter turn.
    matrix = composeAffine(
      matrix,
      options.orientation === 'upright-physical'
        ? COUNTER_CLOCKWISE_QUARTER_TURN
        : options.orientation === 'upright-physical-transposed'
          ? TRANSPOSE
          : CLOCKWISE_QUARTER_TURN,
    );
    [localWidthPt, localHeightPt] = [localHeightPt, localWidthPt];
  }
  const widthPt = localWidthPt * Math.hypot(matrix.a, matrix.b);
  const heightPt = localHeightPt * Math.hypot(matrix.c, matrix.d);
  // The painters do no visible work for a non-positive destination. Invalid
  // retained numbers are caught by the document-layout invariant boundary.
  if (!Number.isFinite(widthPt) || !Number.isFinite(heightPt)
    || !(widthPt > 0) || !(heightPt > 0)) return;
  context.rasterPaintOccurrences.push(Object.freeze({
    resourceKey,
    resourceKind,
    widthPt,
    heightPt,
  }));
}

function collectDrawingRasterPaintOccurrences(
  drawing: DrawingLayout,
  projection: NodeProjection,
  context: ProjectionContext,
): void {
  if (!context.collectRasterPaintOccurrences
    || context.emittedRasterDrawings.has(drawing.id)) return;
  context.emittedRasterDrawings.add(drawing.id);
  for (const command of drawing.commands) {
    if (command.kind === 'resource' && command.resourceKind !== 'math') {
      appendRasterPaintOccurrence(
        context,
        command.resourceKey,
        command.resourceKind,
        command.rect,
        projection.pointToPage,
        { orientation: command.orientation },
      );
      continue;
    }
    if (command.kind === 'watermark-text' && command.imageResourceKey) {
      appendRasterPaintOccurrence(context, command.imageResourceKey, 'image', command.maskBounds ?? command.rect, projection.pointToPage);
    }
    if (command.kind !== 'drawingml-image-fill') continue;
    // Part 4 §§19.1.2.12/.21: a physical textured pen has ink even on
    // a zero-height/width line. Decode against its acquired mask extent;
    // allocation-only demand would silently classify this visible pen as empty.
    if (command.strokeMask && command.maskBounds) {
      appendRasterPaintOccurrence(context, command.resourceKey, 'image', command.maskBounds, projection.pointToPage);
      continue;
    }
    const { x, y, w, h } = command.plan.rect;
    const fillRect = command.fillRect ?? { l: 0, t: 0, r: 0, b: 0 };
    appendRasterPaintOccurrence(context, command.resourceKey, 'image', {
      xPt: x + fillRect.l * w,
      yPt: y + fillRect.t * h,
      widthPt: w * (1 - fillRect.l - fillRect.r),
      heightPt: h * (1 - fillRect.t - fillRect.b),
    }, projection.pointToPage);
  }
}

function pageRegionsByDomain(
  page: LayoutPage,
): ReadonlyMap<string, LayoutPage['sectionRegions'][number]> {
  const byId = new Map(page.sectionRegions.map((region) => [region.id, region]));
  const byDomain = new Map<string, LayoutPage['sectionRegions'][number]>();
  for (const region of page.sectionRegions) {
    for (const flowDomainId of region.flowDomainIds) {
      byDomain.set(flowDomainId, region);
    }
  }
  for (const domain of page.flowDomains) {
    if (domain.kind !== 'footnote' && domain.kind !== 'endnote'
      && domain.sectionRegionId === undefined) continue;
    const storyRegion = domain.sectionRegionId
      ? byId.get(domain.sectionRegionId)
      : page.sectionRegions[0];
    if (!storyRegion) {
      throw new Error(
        `${domain.id} references missing page story region ${domain.sectionRegionId ?? '<default>'}`,
      );
    }
    byDomain.set(domain.id, storyRegion);
  }
  return byDomain;
}

function pointToPageForRoot(
  regionByDomain: ReadonlyMap<string, LayoutPage['sectionRegions'][number]>,
  root: Pick<PageLayerRoot, 'coordinateSpace' | 'node'>,
): Matrix2DData {
  if (root.coordinateSpace === 'upright-physical') return IDENTITY_AFFINE;
  const matrix = regionByDomain.get(root.node.flowDomainId)
    ?.coordinateSpace.logicalToPhysical;
  return matrix ?? IDENTITY_AFFINE;
}

function projectionForEntry(
  context: ProjectionContext,
  entry: PagePaintDrawingEntry,
): NodeProjection {
  const rootPointToPage = context.rootPointToPage.get(entry.rootNodeId);
  if (!rootPointToPage) {
    throw new Error(`Drawing entry ${entry.node.id} references missing root ${entry.rootNodeId}`);
  }
  let pointToPage = rootPointToPage;
  const clips: ElementClipGeometry[] = [];
  for (const frame of entry.frames) {
    if (frame.kind === 'transform') {
      pointToPage = composeAffine(pointToPage, frame.transform);
    } else {
      clips.push(Object.freeze({ bounds: frame.clip, pointToPage }));
    }
  }
  return {
    pointToPage,
    layoutTranslationPt: entry.layoutTranslationPt,
    rootNodeId: entry.rootNodeId,
    paintOrderIndex: context.drawingPaintOrder.get(entry.node.id) ?? -1,
    clips: Object.freeze(clips),
  };
}

function withClip(
  projection: NodeProjection,
  bounds: LayoutRect | undefined,
  rects?: readonly LayoutRect[],
): NodeProjection {
  if (rects) {
    // A union clip keeps only its rectangles with area; with none left it
    // clips everything, as the Canvas clip does.
    const regions = rects.filter((rect) => rect.widthPt > 0 && rect.heightPt > 0);
    if (regions.length === 0) {
      return {
        ...projection,
        clips: Object.freeze([
          ...projection.clips,
          Object.freeze({
            bounds: Object.freeze({ xPt: bounds?.xPt ?? 0, yPt: bounds?.yPt ?? 0, widthPt: 0, heightPt: 0 }),
            pointToPage: projection.pointToPage,
            rects: Object.freeze([]),
          }),
        ]),
      };
    }
    rects = regions;
    let left = Infinity;
    let top = Infinity;
    let right = -Infinity;
    let bottom = -Infinity;
    for (const rect of rects) {
      left = Math.min(left, rect.xPt);
      top = Math.min(top, rect.yPt);
      right = Math.max(right, rect.xPt + rect.widthPt);
      bottom = Math.max(bottom, rect.yPt + rect.heightPt);
    }
    return {
      ...projection,
      clips: Object.freeze([
        ...projection.clips,
        Object.freeze({
          bounds: Object.freeze({ xPt: left, yPt: top, widthPt: right - left, heightPt: bottom - top }),
          pointToPage: projection.pointToPage,
          rects: Object.freeze([...rects]),
        }),
      ]),
    };
  }
  if (!bounds) return projection;
  return {
    ...projection,
    clips: Object.freeze([
      ...projection.clips,
      Object.freeze({ bounds, pointToPage: projection.pointToPage }),
    ]),
  };
}

function placedChildProjection(
  child: ParagraphLayout | TableLayout,
  placement: Readonly<{ xPt: number; yPt: number }>,
  parent: NodeProjection,
): NodeProjection {
  const dxPt = placement.xPt - child.flowBounds.xPt;
  const dyPt = placement.yPt - child.flowBounds.yPt;
  return {
    ...parent,
    pointToPage: composeAffine(
      parent.pointToPage,
      translationAffine(dxPt, dyPt),
    ),
    layoutTranslationPt: {
      xPt: parent.layoutTranslationPt.xPt + dxPt,
      yPt: parent.layoutTranslationPt.yPt + dyPt,
    },
  };
}

function drawingTextBoxes(
  byId: ReadonlyMap<string, TextBoxLayout>,
  drawing: DrawingLayout,
): readonly TextBoxLayout[] {
  return (drawing.textBoxIds ?? []).flatMap((id) => {
    const textBox = byId.get(id);
    return textBox ? [textBox] : [];
  });
}

function visitTextBox(
  textBox: TextBoxLayout,
  projection: NodeProjection,
  context: ProjectionContext,
  storyAnchorClips = projection.clips,
): void {
  if (context.emittedTextBoxes.has(textBox.id)) return;
  context.emittedTextBoxes.add(textBox.id);
  // A text box story is its own coordinate root: its resolved floating-table
  // placements and the page-owned axes of drawings anchored in it are stated
  // in story coordinates (story-page-frames.ts), which `pointToPage` already
  // maps. Only translations taken inside the story are undone for them, never
  // those that placed the box's own paragraph (a table cell's).
  const transformedProjection: NodeProjection = {
    ...projection,
    pointToPage: composeAffine(projection.pointToPage, textBox.transform),
    layoutTranslationPt: { xPt: 0, yPt: 0 },
    textBoxVerticalMode: textBox.verticalMode ?? projection.textBoxVerticalMode,
  };
  // As paint clips the story: to the authored text rectangles when the box
  // has them, otherwise to its clip bounds.
  const textBoxProjection = withClip(transformedProjection, textBox.clipBounds, textBox.clipRects);
  // WORD_STORY_VML_PAGE_POSITION: the story's page-positioned VML shapes are
  // indexed in the box's host frame, as paint draws them. They bypass the
  // box's transform and the host paragraph's clips. The story visit skips them.
  // Index order follows paint order: behind-text shapes, the story, then the
  // other shapes, each in stacking order.
  const anchors = storyPagePositionedAnchors(textBox.story.blocks);
  for (const { drawing } of anchors) context.hostFrameDrawings.add(drawing.id);
  const anchorProjection = { ...projection, clips: storyAnchorClips };
  const visitAnchors = (behindDoc: boolean) => {
    for (const { owner, drawing } of anchors) {
      if ((drawing.anchorLayer?.behindDoc === true) !== behindDoc) continue;
      visitDrawing(new Map(owner.textBoxes.map((box) => [box.id, box])), drawing, anchorProjection, context);
    }
  };
  visitAnchors(true);
  for (const block of textBox.story.blocks) {
    visitNode(block, textBoxProjection, context);
  }
  visitAnchors(false);
}

function visitDrawing(
  textBoxesById: ReadonlyMap<string, TextBoxLayout>,
  drawing: DrawingLayout,
  projection: NodeProjection,
  context: ProjectionContext,
  storyAnchorClips?: readonly ElementClipGeometry[],
): void {
  const textBoxes = drawingTextBoxes(textBoxesById, drawing);
  const retainedEntry = context.drawingEntries.get(drawing.id);
  const promoted = retainedEntry?.rootNodeId === projection.rootNodeId ? retainedEntry : undefined;
  const drawingProjection = promoted ? projectionForEntry(context, promoted) : projection;
  const ownedProjection = drawingOwnedContentProjection(
    drawing, withClip(drawingProjection, promoted?.hostParagraphClip),
  );
  collectDrawingRasterPaintOccurrences(drawing, ownedProjection, context);
  if (context.collectDrawings && !context.emittedDrawings.has(drawing.id)) {
    context.emittedDrawings.add(drawing.id);
    context.drawings.push(Object.freeze({
      drawing,
      textBoxes,
      pointToPage: ownedProjection.pointToPage,
      clips: ownedProjection.clips,
      paintOrderIndex: ownedProjection.paintOrderIndex,
      sourceOrder: context.drawingSourceOrder++,
    }));
  }
  for (const textBox of textBoxes) {
    // Story anchors bypass the host paragraph clip and keep the entry's
    // story anchor clip, applied before the drawing's own transforms as
    // paint applies it (paint/canvas-text.ts paintDrawingWithOwnedTextBoxes).
    visitTextBox(textBox, ownedProjection, context, promoted
      ? withClip(drawingProjection, promoted.storyAnchorClip).clips : storyAnchorClips);
  }
}

function drawingOwnedContentProjection(
  drawing: DrawingLayout,
  drawingProjection: NodeProjection,
): NodeProjection {
  const translation = drawingProjection.layoutTranslationPt;
  const undoX = drawing.anchorLayer?.horizontalOwnership === 'page'
    ? -translation.xPt : 0;
  const undoY = drawing.anchorLayer?.verticalOwnership === 'page'
    ? -translation.yPt : 0;
  let ownedProjection = undoX === 0 && undoY === 0
    ? drawingProjection
    : {
        ...drawingProjection,
        pointToPage: composeAffine(
          drawingProjection.pointToPage,
          translationAffine(undoX, undoY),
        ),
      };
  if (drawing.orientation === 'upright-physical') {
    if (!drawing.transform) {
      throw new Error(`Upright physical drawing ${drawing.id} is missing its logical transform`);
    }
    ownedProjection = {
      ...ownedProjection,
      pointToPage: composeAffine(ownedProjection.pointToPage, drawing.transform),
    };
  }
  return ownedProjection;
}

/** A line's point-to-page matrix: its paragraph's, composed with the line's
 * own paint frame (line-frame.ts) as paint composes it. */
function lineProjectionPointToPage(
  paragraph: ParagraphLayout,
  line: ParagraphLayout['lines'][number],
  projection: NodeProjection,
): Matrix2DData {
  const lineFrame = projection.lineFramed ? null : lineFrameTransform(paragraph, line);
  return lineFrame ? composeAffine(projection.pointToPage, lineFrame) : projection.pointToPage;
}

/** The box a tab or inline object is painted in on its line, in the line's
 * coordinates: its bounds, or for a picture or drawing the part its line clip
 * leaves. A turned picture is its visible outline cut by the clips it is
 * painted under (`clips`, with the line's `pointToPage`), then bounded: the
 * bounding box of the whole outline could reach into a clip the picture
 * itself never enters. An object of which nothing is left keeps its place
 * with a box without height: it still owns its source run, so a reader that
 * marks that run finds it, with nothing to mark. Null for a tab without a
 * box. */
function inlineContentBounds(
  placement: Extract<ParagraphLayout['lines'][number]['placements'][number], { kind: 'tab' | 'resource' | 'drawing' }>,
  pointToPage: Matrix2DData,
  clips: readonly ElementClipGeometry[],
): LayoutRect | null {
  if (placement.kind === 'tab') return placement.bounds ?? null;
  const hidden = { ...placement.bounds, heightPt: 0 };
  if (placement.kind === 'resource') {
    if (!placement.lineClip && !placement.rotationDeg) return placement.bounds;
    let pieces: PointPt[][] = [[...resourcePlacementOutline(placement)]];
    if (placement.rotationDeg) {
      for (const clip of clips) {
        pieces = pieces.flatMap((piece) => {
          // The piece in the clip's own space, cut by each of its rectangles.
          const local = piece.map((point) => inverseMapAffinePoint(clip.pointToPage, mapAffinePoint(pointToPage, point)));
          if (local.some((point) => point === null)) return [piece];
          return (clip.rects ?? [clip.bounds]).map((rect) => cutToRect(local as PointPt[], rect)
            .flatMap((point) => inverseMapAffinePoint(pointToPage, mapAffinePoint(clip.pointToPage, point)) ?? []));
        }).filter((piece) => piece.length >= 3);
      }
    }
    let left = Infinity;
    let top = Infinity;
    let right = -Infinity;
    let bottom = -Infinity;
    for (const point of pieces.flat()) {
      left = Math.min(left, point.xPt);
      top = Math.min(top, point.yPt);
      right = Math.max(right, point.xPt);
      bottom = Math.max(bottom, point.yPt);
    }
    return right - left > 1e-9 && bottom - top > 1e-9
      ? { xPt: left, yPt: top, widthPt: right - left, heightPt: bottom - top } : hidden;
  }
  const clip = placement.lineClip;
  if (!clip) return placement.bounds;
  const top = Math.max(placement.bounds.yPt, placement.bounds.yPt + clip.topPt);
  const bottom = Math.min(placement.bounds.yPt + placement.bounds.heightPt, placement.bounds.yPt + clip.bottomPt);
  return bottom > top ? { ...placement.bounds, yPt: top, heightPt: bottom - top } : hidden;
}

/** A convex polygon cut to an axis-aligned rectangle of its own space
 * (Sutherland-Hodgman); empty when nothing is inside. */
function cutToRect(polygon: readonly PointPt[], rect: LayoutRect): PointPt[] {
  const edges: readonly (readonly ['xPt' | 'yPt', number, 1 | -1])[] = [
    ['xPt', rect.xPt, 1], ['xPt', rect.xPt + rect.widthPt, -1], ['yPt', rect.yPt, 1], ['yPt', rect.yPt + rect.heightPt, -1],
  ];
  let points = [...polygon];
  for (const [axis, edge, side] of edges) {
    const kept: PointPt[] = [];
    for (let index = 0; index < points.length; index += 1) {
      const current = points[index]!;
      const previous = points[(index + points.length - 1) % points.length]!;
      const currentIn = side * (current[axis] - edge) >= 0;
      const previousIn = side * (previous[axis] - edge) >= 0;
      if (currentIn !== previousIn) {
        const t = (edge - previous[axis]) / (current[axis] - previous[axis]);
        kept.push({ xPt: previous.xPt + t * (current.xPt - previous.xPt), yPt: previous.yPt + t * (current.yPt - previous.yPt) });
      }
      if (currentIn) kept.push(current);
    }
    points = kept;
    if (points.length === 0) break;
  }
  return points;
}

/** A line's placements as text is read, found and copied: in their order from
 * the left, but a placement of spaces alone after the text that it follows in
 * the source. A right-to-left line draws such a space left of that text, or
 * hangs it at its other end (WORD_RTL_LINE_END_SPACE_HANGS). */
function readingPlacements(placements: readonly ParagraphPlacement[]): readonly ParagraphPlacement[] {
  const follows = (previous: ParagraphPlacement | undefined, space: ParagraphPlacement): boolean =>
    previous?.kind === 'text' && previous.text.length > 0 && previous.range.end === space.range.start;
  const moved = placements.filter((placement, index) =>
    placement.kind === 'text' && /^ +$/u.test(placement.text) && !follows(placements[index - 1], placement));
  if (moved.length === 0) return placements;
  const result = [...placements];
  for (const space of moved.sort((left, right) => left.range.start - right.range.start)) {
    const owner = result.find((candidate) => follows(candidate, space));
    if (!owner) continue;
    result.splice(result.indexOf(space), 1);
    result.splice(result.indexOf(owner) + 1, 0, space);
  }
  return result;
}

const joinedTextKey = (key: string, runIndex: number): string => `${key} ${runIndex}`;

const isJoined = (parts: readonly AuthoredRunPart[]): boolean =>
  parts.some(({ from, to }) => from > 0 || to < Infinity);

function recordJoinedText(
  paragraph: ParagraphLayout,
  { sourceRunIndex, range }: Pick<SourceOwnedTextGeometry, 'sourceRunIndex' | 'range'>,
  { locations, joinedText }: ProjectionContext,
): void {
  if (!locations || sourceRunIndex === undefined) return;
  const key = sourceKey(paragraph.source);
  if (!isJoined(locations.partsOf(key, sourceRunIndex))) return;
  const run = joinedTextKey(key, sourceRunIndex);
  const known = joinedText.get(run) ?? range;
  joinedText.set(run, { start: Math.min(known.start, range.start), end: Math.max(known.end, range.end) });
}

function visitParagraph(
  paragraph: ParagraphLayout,
  projection: NodeProjection,
  context: ProjectionContext,
): void {
  const { cellContentClip, ...unclippedProjection } = withClip(projection, paragraph.clipBounds);
  const paragraphProjection: NodeProjection = unclippedProjection;
  // WORD_CELL_CONTENT_CLIP: the projection of content painted under the cell clip.
  const clippedProjection: NodeProjection = cellContentClip
    ? { ...paragraphProjection, clips: Object.freeze([...paragraphProjection.clips, cellContentClip]) }
    : paragraphProjection;
  const escapingDrawingIds = new Set(cellContentClip ? paragraph.lines.flatMap((line) => line.placements.flatMap(
    (placement) => placement.kind === 'drawing' && placement.escapesCellClip ? [placement.drawingId] : [],
  )) : []);
  // An inline drawing is line content: it projects through its owning
  // line's frame, as paint draws it (line-frame.ts).
  const inlineDrawingLines = new Map<string, ParagraphLayout['lines'][number]>();
  if (paragraph.lineFrame !== undefined) {
    for (const line of paragraph.lines) {
      for (const placement of line.placements) {
        if (placement.kind === 'drawing') inlineDrawingLines.set(placement.drawingId, line);
      }
    }
  }
  const inlineDrawingProjection = (drawing: DrawingLayout): NodeProjection => {
    const line = drawing.anchorLayer ? undefined : inlineDrawingLines.get(drawing.id);
    const base = drawing.anchorLayer || escapingDrawingIds.has(drawing.id)
      ? paragraphProjection : clippedProjection;
    return line && !base.lineFramed && paragraph.lineFrame !== undefined
      ? {
          ...base,
          lineFramed: true,
          pointToPage: lineProjectionPointToPage(paragraph, line, base),
        }
      : base;
  };
  const textBoxesById = new Map(
    paragraph.textBoxes.map((textBox) => [textBox.id, textBox]),
  );
  if (
    context.collectCompletedParagraphSources
    && paragraph.continuation?.continuesOnNext !== true
  ) {
    context.completedParagraphSources.add(sourceKey(paragraph.source));
  }
  if (context.collectLines) {
    for (const line of paragraph.lines) {
      context.lines.push({
        line,
        pointToPage: lineProjectionPointToPage(paragraph, line, projection),
        clips: clippedProjection.clips,
        rootNodeId: projection.rootNodeId,
        rootPointToPage: context.rootPointToPage.get(projection.rootNodeId) ?? IDENTITY_AFFINE,
      });
    }
  }
  if (context.collectTextRuns || context.collectTextRunSources) {
    const inlineTextDrawings = new Map(paragraph.drawings
      .filter((drawing) => !drawing.anchorLayer && (drawing.textBoxIds?.length ?? 0) > 0)
      .map((drawing) => [drawing.id, drawing]));
    const inlineDrawingRunIndexes = new Map(paragraph.drawings.flatMap((drawing) => {
      const runIndex = drawing.source.path.at(-1);
      return !drawing.anchorLayer && runIndex !== undefined && Number.isSafeInteger(runIndex) && runIndex >= 0
        ? [[drawing.id, runIndex] as const] : [];
    }));
    for (const line of paragraph.lines) {
      const linePointToPage = lineProjectionPointToPage(paragraph, line, projection);
      for (const retained of readingPlacements(line.placements)) {
        // ECMA-376 §20.4.2.8: an inline drawing occupies its run's place in
        // paragraph flow. Library selection policy includes nested text there
        // for copy; floating stories keep their separate reading-order policy.
        if (retained.kind === 'drawing') {
          const drawing = inlineTextDrawings.get(retained.drawingId);
          if (drawing) visitDrawing(textBoxesById, drawing, inlineDrawingProjection(drawing), context, projection.clips);
        }
        // A tab or an inline object occupies its run's place on the line:
        // readers that mark a range of source runs (comments) cover it, and
        // a paragraph that holds only such content still has geometry.
        // It counts in the text of a joined run.
        if (retained.kind === 'tab') recordJoinedText(paragraph, retained, context);
        if (retained.kind === 'tab' || retained.kind === 'resource' || retained.kind === 'drawing') {
          const runIndex = retained.kind === 'drawing'
            ? inlineDrawingRunIndexes.get(retained.drawingId) : retained.sourceRunIndex;
          const contentClips = retained.kind !== 'tab' && retained.escapesCellClip ? paragraphProjection.clips : clippedProjection.clips;
          const bounds = inlineContentBounds(retained, linePointToPage, contentClips);
          if (runIndex !== undefined && bounds && (retained.kind !== 'resource' || retained.resourceKind !== 'picture-bullet')) {
            if (context.collectTextRuns) {
              context.runs.push(Object.freeze({
                inlineContent: retained.kind === 'tab' ? 'tab' as const : 'object' as const,
                bounds,
                sourceRunIndex: runIndex,
                pointToPage: linePointToPage,
                clips: contentClips,
                source: paragraph.source,
                ...(paragraph.paragraphId !== undefined ? { paragraphId: paragraph.paragraphId } : {}),
              }));
            }
            if (context.collectTextRunSources) {
              const key = sourceKey(paragraph.source);
              const indices = context.sourceRuns.get(key) ?? new Set<number>();
              if (!context.sourceRuns.has(key)) context.sourceRuns.set(key, indices);
              indices.add(runIndex);
            }
          }
        }
        if (retained.kind === 'text' && retained.hidden !== true) for (const placement of sourceOwnedTextPlacements(retained)) {
          recordJoinedText(paragraph, placement, context);
          if (context.collectTextRuns) {
            context.runs.push(Object.freeze({
              placement,
              pointToPage: linePointToPage,
              clips: clippedProjection.clips,
              clusterBoxes: placement.clusterBoxes,
              source: paragraph.source,
              ...(paragraph.paragraphId !== undefined
                ? { paragraphId: paragraph.paragraphId }
                : {}),
              ...(paragraph.continuation?.continuesFromPrevious ? { continues: true as const } : {}),
            }));
          }
          if (
            context.collectTextRunSources
            && placement.sourceRunIndex !== undefined
            && placement.text.length > 0
          ) {
            const key = sourceKey(paragraph.source);
            const indices = context.sourceRuns.get(key) ?? new Set<number>();
            if (!context.sourceRuns.has(key)) context.sourceRuns.set(key, indices);
            indices.add(placement.sourceRunIndex);
            const textIndices = context.sourceTextRuns.get(key) ?? new Set<number>();
            if (!context.sourceTextRuns.has(key)) context.sourceTextRuns.set(key, textIndices);
            textIndices.add(placement.sourceRunIndex);
          }
        }
      }
    }
  }
  if (context.collectRasterPaintOccurrences) {
    for (const line of paragraph.lines) {
      const linePointToPage = lineProjectionPointToPage(paragraph, line, paragraphProjection);
      for (const placement of line.placements) {
        if (placement.kind !== 'resource' || placement.resourceKind === 'math') continue;
        appendRasterPaintOccurrence(
          context,
          placement.resourceKey,
          placement.resourceKind,
          placement.bounds,
          linePointToPage,
          {
            orientation: placement.orientation,
            textBoxVerticalMode: paragraphProjection.textBoxVerticalMode,
          },
        );
      }
    }
  }

  const ownedTextBoxIds = new Set<string>();
  const drawingsInSourceOrder = paragraph.drawings
    .map((drawing, index) => {
      const runIndex = drawing.source.path.at(-1);
      if (runIndex === undefined || !Number.isSafeInteger(runIndex) || runIndex < 0) {
        throw new Error(`Drawing ${drawing.id} has no retained paragraph run index`);
      }
      return { drawing, index, runIndex };
    })
    .sort((left, right) => left.runIndex - right.runIndex || left.index - right.index);
  const inlineResourcesInSourceOrder = context.collectDrawings
    ? paragraph.lines.flatMap((line) =>
        line.placements.flatMap((placement, index) => {
          if (placement.kind !== 'resource' ||
            (placement.resourceKind !== 'image' && placement.resourceKind !== 'chart') ||
            placement.sourceRunIndex === undefined) return [];
          return [{
            placement: placement as ResourcePlacement & Readonly<{ resourceKind: 'image' | 'chart' }>,
            index,
            runIndex: placement.sourceRunIndex,
            pointToPage: lineProjectionPointToPage(paragraph, line, paragraphProjection),
          }];
        }))
    : [];
  for (const { drawing } of drawingsInSourceOrder) {
    for (const id of drawing.textBoxIds ?? []) ownedTextBoxIds.add(id);
  }
  // Element index order is paint order (paint/canvas-text.ts
  // paintParagraphContents), so a reverse hit test meets the topmost element
  // first: behind-text
  // anchored drawings, the lines' inline resources, inline drawings (and
  // the stories they own), then the other anchored drawings, each anchor
  // layer in stacking order.
  const stacking = (left: DrawingLayout, right: DrawingLayout) =>
    left.anchorLayer!.relativeHeight - right.anchorLayer!.relativeHeight
      || left.anchorLayer!.sourceOrder - right.anchorLayer!.sourceOrder;
  const anchored = paragraph.drawings.filter((drawing) => drawing.anchorLayer);
  // Text runs keep reading (source) order, whatever the stacking.
  const elementsInPaintOrder = !context.collectDrawings ? [
    ...drawingsInSourceOrder.map(({ drawing, runIndex, index }) => ({ kind: 'drawing' as const, drawing, runIndex, index })),
    ...inlineResourcesInSourceOrder.map((entry) => ({ kind: 'resource' as const, ...entry })),
  ].sort((left, right) => left.runIndex - right.runIndex || left.index - right.index) : [
    ...anchored.filter((drawing) => drawing.anchorLayer!.behindDoc).sort(stacking)
      .map((drawing) => ({ kind: 'drawing' as const, drawing })),
    ...inlineResourcesInSourceOrder.map((entry) => ({ kind: 'resource' as const, ...entry })),
    ...paragraph.drawings.filter((drawing) => !drawing.anchorLayer)
      .map((drawing) => ({ kind: 'drawing' as const, drawing })),
    ...anchored.filter((drawing) => !drawing.anchorLayer!.behindDoc).sort(stacking)
      .map((drawing) => ({ kind: 'drawing' as const, drawing })),
  ];
  for (const entry of elementsInPaintOrder) {
    if (entry.kind === 'drawing') {
      if (context.hostFrameDrawings.has(entry.drawing.id)) continue;
      visitDrawing(textBoxesById, entry.drawing, inlineDrawingProjection(entry.drawing), context, projection.clips);
      continue;
    }
    if (!context.collectDrawings) continue;
    context.inlineResources.push(Object.freeze({
      placement: entry.placement,
      source: Object.freeze({
        ...paragraph.source,
        path: Object.freeze([...paragraph.source.path, entry.runIndex]),
      }),
      pointToPage: entry.pointToPage,
      clips: entry.placement.escapesCellClip ? paragraphProjection.clips : clippedProjection.clips,
      paintOrderIndex: paragraphProjection.paintOrderIndex,
      sourceOrder: context.drawingSourceOrder++,
    }));
  }
  for (const textBox of paragraph.textBoxes) {
    if (!ownedTextBoxIds.has(textBox.id)) {
      visitTextBox(textBox, clippedProjection, context, projection.clips);
    }
  }
}

function visitTable(
  table: TableLayout,
  projection: NodeProjection,
  context: ProjectionContext,
): void {
  const tableProjection = withClip(projection, table.clipBounds);
  for (const row of table.rows) {
    for (const cell of row.cells) {
      const ownsContinuationPaint = cell.visualMergeOwnership === 'continuation';
      if (cell.verticalMerge === 'continue' && !ownsContinuationPaint) continue;
      const cellProjection = withClip(tableProjection, cell.clipBounds);
      if (cell.verticalText) {
        // ECMA-376 §17.4.72: map the rotated local frame into the table.
        const rotatedProjection: NodeProjection = {
          ...cellProjection,
          pointToPage: composeAffine(cellProjection.pointToPage, cell.verticalText.transform),
          textBoxVerticalMode: cell.verticalText.mode,
        };
        for (const block of cell.blocks) {
          visitNode(block.layout, placedChildProjection(block.layout, {
            xPt: cell.contentBounds.xPt,
            yPt: block.offsetPt,
          }, rotatedProjection), context);
        }
        continue;
      }
      // WORD_CELL_CONTENT_CLIP: the cell's paragraphs, not its nested tables.
      const paragraphProjection: NodeProjection = cell.contentClipBounds
        ? {
            ...cellProjection,
            cellContentClip: Object.freeze({
              bounds: cell.contentClipBounds,
              pointToPage: cellProjection.pointToPage,
            }),
          }
        : cellProjection;
      for (const block of cell.blocks) {
        const child = block.layout;
        visitNode(child, placedChildProjection(child, tableCellBlockPlacement(cell, block),
          child.kind === 'paragraph'
            ? paragraphProjection : withClip(cellProjection, block.cellClipBounds && {
              ...block.cellClipBounds,
              xPt: cell.flowBounds.xPt + block.cellClipBounds.xPt,
              yPt: cell.flowBounds.yPt + block.cellClipBounds.yPt,
            })), context);
      }
    }
  }
  for (const placement of table.resolvedFloatingTables ?? []) {
    visitNode(placement.child, placedChildProjection(placement.child, {
      xPt: placement.xPt - projection.layoutTranslationPt.xPt,
      yPt: placement.yPt - projection.layoutTranslationPt.yPt,
    }, tableProjection), context);
  }
}

function visitNode(
  node: PaintNode,
  projection: NodeProjection,
  context: ProjectionContext,
): void {
  switch (node.kind) {
    case 'paragraph':
      visitParagraph(node, projection, context);
      return;
    case 'table':
      visitTable(node, projection, context);
      return;
    case 'note': {
      // Separator/notice paragraphs carry only zero-advance participants, so
      // they add source ownership but no selectable text.
      if (node.leading?.paragraph) visitNode(node.leading.paragraph, projection, context);
      for (const block of node.leading?.followingParagraphs ?? []) visitNode(block, projection, context);
      for (const block of node.story.blocks) {
        visitNode(block, withClip(projection, node.story.clipBounds), context);
      }
      if (node.trailing?.paragraph) visitNode(node.trailing.paragraph, projection, context);
      for (const block of node.trailing?.followingParagraphs ?? []) visitNode(block, projection, context);
      return;
    }
    case 'textbox':
      visitTextBox(node, projection, context);
      return;
    case 'drawing': {
      const entry = context.drawingEntries.get(node.id);
      visitDrawing(
        new Map((entry?.textBoxes ?? []).map((textBox) => [textBox.id, textBox])),
        node,
        projection,
        context,
      );
      return;
    }
    default: {
      const exhaustive: never = node;
      throw new Error(`Unknown text-index node: ${String(exhaustive)}`);
    }
  }
}

/**
 * Indexes retained text placements in physical page points. Sequence follows
 * semantic reading order; paint order contributes only already-materialized
 * anchor frame geometry.
 */
function pageGeometryIndex(
  layout: DocumentLayout,
  pageIndex: number,
  options: Readonly<{
    collectTextRuns: boolean;
    collectTextRunSources: boolean;
    collectCompletedParagraphSources?: boolean;
    collectDrawings: boolean;
    collectLines?: boolean;
    collectRasterPaintOccurrences?: boolean;
  }>,
): ProjectionContext {
  const page = layout.pages[pageIndex];
  if (!page) throw new RangeError(`Page index ${pageIndex} is out of range`);
  const roots = new Map(page.layers.roots.map((root) => [root.node.id, root]));
  const regionByDomain = pageRegionsByDomain(page);
  const rootPointToPage = new Map(page.layers.roots.map((root) => [
    root.node.id,
    pointToPageForRoot(regionByDomain, root),
  ]));
  const drawingEntries = new Map<string, PagePaintDrawingEntry>();
  const drawingPaintOrder = new Map<string, number>();
  const rootPaintOrder = new Map<string, number>();
  for (const [index, entry] of page.layers.paintOrder.entries()) {
    if (entry.kind === 'drawing') drawingEntries.set(entry.node.id, entry);
    if (entry.kind === 'drawing') drawingPaintOrder.set(entry.node.id, index);
    else rootPaintOrder.set(entry.node.id, index);
  }
  const context: ProjectionContext = {
    ...options,
    collectCompletedParagraphSources: options.collectCompletedParagraphSources === true,
    collectRasterPaintOccurrences: options.collectRasterPaintOccurrences === true,
    drawingEntries,
    rootPointToPage,
    rootPaintOrder,
    drawingPaintOrder,
    emittedTextBoxes: new Set(),
    emittedDrawings: new Set(),
    hostFrameDrawings: new Set(),
    runs: [],
    sourceRuns: new Map(),
    sourceTextRuns: new Map(),
    completedParagraphSources: new Set(),
    locations: options.collectTextRuns || options.collectTextRunSources
      ? authoredLocationsOfLayout(layout) : undefined,
    joinedText: new Map(),
    drawings: [],
    lines: [],
    inlineResources: [],
    rasterPaintOccurrences: [],
    emittedRasterDrawings: new Set(),
    drawingSourceOrder: 0,
  };
  // ECMA-376 §17.2.1: the page background's picture brushes are painted in
  // physical page points before every page root, outside the story graph.
  if (context.collectRasterPaintOccurrences) {
    for (const command of page.pageBackground?.commands ?? []) {
      if (command.kind !== 'drawingml-image-fill') continue;
      const { x, y, w, h } = command.plan.rect;
      const fillRect = command.fillRect ?? { l: 0, t: 0, r: 0, b: 0 };
      appendRasterPaintOccurrence(context, command.resourceKey, 'image', {
        xPt: x + fillRect.l * w,
        yPt: y + fillRect.t * h,
        widthPt: w * (1 - fillRect.l - fillRect.r),
        heightPt: h * (1 - fillRect.t - fillRect.b),
      }, IDENTITY_AFFINE);
    }
  }
  const rootOrder = context.collectRasterPaintOccurrences
    ? page.layers.roots.map(({ node }) => node.id)
    : page.readingOrder;
  for (const nodeId of rootOrder) {
    const root = roots.get(nodeId);
    if (!root) throw new Error(`Reading-order node ${nodeId} is not a page root`);
    const pointToPage = rootPointToPage.get(nodeId);
    if (!pointToPage) throw new Error(`Reading-order node ${nodeId} has no page projection`);
    visitNode(root.node, {
      pointToPage,
      layoutTranslationPt: { xPt: 0, yPt: 0 },
      rootNodeId: root.node.id,
      paintOrderIndex: rootPaintOrder.get(root.node.id) ?? -1,
      clips: EMPTY_CLIPS,
    }, context);
  }
  return context;
}

type JoinedTextPage = Pick<ProjectionContext, 'joinedText' | 'completedParagraphSources'>;

interface JoinedPages {
  readonly pages: Map<number, JoinedTextPage>;
  readonly starts: Map<number, ReadonlyMap<string, number>>;
}

const joinedPagesByLayout = new WeakMap<DocumentLayout, JoinedPages>();

/** Where the text of each joined run on a page starts, by joinedTextKey: there
 * or on an earlier page that its paragraph comes from. Each page is read
 * once, whatever the pages asked for. */
function joinedStarts(layout: DocumentLayout, pageIndex: number, own: JoinedTextPage): ReadonlyMap<string, number> {
  const known = joinedPagesByLayout.get(layout) ?? { pages: new Map(), starts: new Map() };
  joinedPagesByLayout.set(layout, known);
  known.pages.set(pageIndex, { joinedText: own.joinedText, completedParagraphSources: own.completedParagraphSources });
  const pageAt = (index: number): JoinedTextPage => {
    let page = known.pages.get(index);
    if (!page) {
      const { joinedText, completedParagraphSources } = pageGeometryIndex(layout, index, {
        collectTextRuns: false,
        collectTextRunSources: true,
        collectCompletedParagraphSources: true,
        collectDrawings: false,
      });
      known.pages.set(index, page = { joinedText, completedParagraphSources });
    }
    return page;
  };
  const comesFrom = (run: string, earlier: JoinedTextPage): boolean => earlier.joinedText.has(run)
    && !earlier.completedParagraphSources.has(run.slice(0, run.lastIndexOf(' ')));
  let first = pageIndex;
  while (first > 0 && !known.starts.has(first)
    && [...pageAt(first).joinedText.keys()].some((run) => comesFrom(run, pageAt(first - 1)))) first -= 1;
  for (let index = first; index <= pageIndex; index += 1) {
    if (known.starts.has(index)) continue;
    const before = known.starts.get(index - 1);
    known.starts.set(index, new Map([...pageAt(index).joinedText].map(([run, { start }]) => [
      run, before && comesFrom(run, pageAt(index - 1)) ? before.get(run)! : start,
    ])));
  }
  return known.starts.get(pageIndex)!;
}

/** Where the document as written has the runs of a page. */
function runLocator(
  layout: DocumentLayout, pageIndex: number, page: JoinedTextPage, locations: AuthoredLocations,
): (geometry: TextRunGeometry | InlineContentGeometry) => ReturnType<AuthoredLocations['locate']> {
  const { joinedText } = page;
  const starts = joinedText.size > 0 ? joinedStarts(layout, pageIndex, page) : undefined;
  return (geometry) => {
    const placed = 'placement' in geometry ? geometry.placement : geometry;
    let offset = 0;
    if ('range' in placed && placed.sourceRunIndex !== undefined) {
      const run = joinedTextKey(sourceKey(geometry.source), placed.sourceRunIndex);
      if (joinedText.has(run)) offset = placed.range.start - starts!.get(run)!;
    }
    return locations.locate(geometry.source, placed.sourceRunIndex, offset);
  };
}

/** The text runs of a page; with `'line-content'`, also the tabs and inline
 * objects between them, in the order their lines hold them. */
export function textRunGeometryForPage(layout: DocumentLayout, pageIndex: number): readonly Authored<TextRunGeometry>[];
export function textRunGeometryForPage(
  layout: DocumentLayout,
  pageIndex: number,
  content: 'line-content',
): readonly (Authored<TextRunGeometry> | Authored<InlineContentGeometry>)[];
export function textRunGeometryForPage(
  layout: DocumentLayout,
  pageIndex: number,
  content?: 'line-content',
): readonly (Authored<TextRunGeometry> | Authored<InlineContentGeometry>)[] {
  const page = pageGeometryIndex(layout, pageIndex, {
    collectTextRuns: true,
    collectTextRunSources: false,
    collectCompletedParagraphSources: true,
    collectDrawings: false,
  });
  const { runs, locations } = page;
  const wanted = content === 'line-content' ? runs : runs.filter((geometry) => 'placement' in geometry);
  if (!locations) return Object.freeze(wanted);
  const locate = runLocator(layout, pageIndex, page, locations);
  const begun = new Map<string, boolean>();
  /** Whether a paragraph of the document, which the view joined to those before
   * it, has text before this page, not only they. */
  const beganBefore = (joined: SourceRef, source: SourceRef): boolean => {
    const key = sourceKey(source);
    let known = begun.get(key);
    if (known === undefined) {
      const first = locations.locate(joined, 0)?.source;
      known = pageIndex === 0 || (first !== undefined && sourceKey(first) === key);
      if (!known) {
        const before = pageGeometryIndex(layout, pageIndex - 1, {
          collectTextRuns: true, collectTextRunSources: false, collectCompletedParagraphSources: true, collectDrawings: false,
        });
        const locateBefore = runLocator(layout, pageIndex - 1, before, locations);
        const texts = before.runs.filter((run) => 'placement' in run && run.placement.sourceRunIndex !== undefined
          && sourceKey(run.source) === sourceKey(joined));
        known = texts.length === 0 || texts.some((run) => {
          const place = locateBefore(run)?.source;
          return place !== undefined && sourceKey(place) === key;
        });
      }
      begun.set(key, known);
    }
    return known;
  };
  return Object.freeze(wanted.map((geometry) => {
    const place = locate(geometry);
    const paragraph = { source: place?.source, paragraphId: place?.paragraphId };
    return 'placement' in geometry
      ? {
          ...geometry, ...paragraph, placement: { ...geometry.placement, sourceRunIndex: place?.runIndex },
          ...(geometry.continues && place && !beganBefore(geometry.source, place.source) ? { continues: undefined } : {}),
        }
      : { ...geometry, ...paragraph, sourceRunIndex: place?.runIndex };
  }));
}

/** The lines of a page as they are painted, those of tables, notes and text
 * boxes included. */
export function lineGeometryForPage(layout: DocumentLayout, pageIndex: number): readonly LineGeometry[] {
  return pageGeometryIndex(layout, pageIndex, {
    collectTextRuns: false,
    collectTextRunSources: false,
    collectDrawings: false,
    collectLines: true,
  }).lines;
}

/** Lightweight index of text placements that actually survived final-state
 * layout. It deliberately omits coordinates, font strings, and transforms;
 * comment-anchor fallback needs only canonical paragraph/run identity. */
export function textRunSourceIndexForDocument(
  layout: DocumentLayout,
): ReadonlyMap<string, ReadonlySet<number>> {
  const result = new Map<string, Set<number>>();
  for (let pageIndex = 0; pageIndex < layout.pages.length; pageIndex += 1) {
    const pageIndexResult = pageGeometryIndex(layout, pageIndex, {
      collectTextRuns: false,
      collectTextRunSources: true,
      collectDrawings: false,
    }).sourceRuns;
    for (const [key, pageIndices] of pageIndexResult) {
      const indices = result.get(key) ?? new Set<number>();
      if (!result.has(key)) result.set(key, indices);
      for (const index of pageIndices) indices.add(index);
    }
  }
  return result;
}

export interface ReviewProjectionIndex {
  readonly renderedRunIndex: ReadonlyMap<string, ReadonlySet<number>>;
  /** The runs of `renderedRunIndex` that hold laid-out text: without the
   * tabs and inline objects, which a range of runs covers but which are no
   * text to stand in for content that is not laid out (a deletion). */
  readonly textRunIndex: ReadonlyMap<string, ReadonlySet<number>>;
  readonly completedSourceKeys: ReadonlySet<string>;
  /** The paragraphs whose text is laid out to its end, also in a table that
   * goes on. */
  readonly endedSourceKeys: ReadonlySet<string>;
  /** The pages, in order, that hold laid-out runs of each paragraph source. */
  readonly sourcePages: ReadonlyMap<string, readonly number[]>;
  /** The runs that a paragraph crossing pages holds on more than one of
   * them, by paragraph source then run index. `continued` lists the pages
   * whose fragment of the run follows an earlier one (the run starts on an
   * earlier page), `continues` those whose fragment is followed by a later
   * one (the run ends on a later page). A paragraph repeated whole on
   * several pages (a header) splits nothing. */
  readonly splitRuns: SplitRunIndex;
}

export type SplitRunIndex = ReadonlyMap<string, ReadonlyMap<number, Readonly<{
  continued: readonly number[];
  continues: readonly number[];
}>>>;

/** The first page holding laid-out runs of each wanted paragraph source key
 * (the page a paragraph crossing a page break begins on). Stops as soon as
 * every key is placed; a key with no laid-out run (outside the published
 * prefix) is absent. */
export function firstPagesOfSources(
  layout: DocumentLayout,
  wanted: ReadonlySet<string>,
): Map<string, number> {
  const result = new Map<string, number>();
  for (let pageIndex = 0; pageIndex < layout.pages.length && result.size < wanted.size; pageIndex += 1) {
    const { sourceRuns } = pageGeometryIndex(layout, pageIndex, {
      collectTextRuns: false,
      collectTextRunSources: true,
      collectDrawings: false,
    });
    for (const key of sourceRuns.keys()) {
      if (wanted.has(key) && !result.has(key)) result.set(key, pageIndex);
    }
  }
  return result;
}

/** Build every index needed by comment/revision projection in one canonical
 * geometry traversal. Progressive publications call this only when review data
 * exists; combining the indexes avoids walking the growing prefix twice. */
export function reviewProjectionIndexForDocument(
  layout: DocumentLayout,
): ReviewProjectionIndex {
  const renderedRunIndex = new Map<string, Set<number>>();
  const textRunIndex = new Map<string, Set<number>>();
  const completedSourceKeys = new Set<string>();
  const sourcePages = new Map<string, number[]>();
  const splitRuns = new Map<string, Map<number, { continued: number[]; continues: number[] }>>();
  // Runs of the paragraphs whose last fragment so far continues, by the last
  // page that holds a fragment of them.
  const continuing = new Map<string, Map<string, number>>();
  const locations = authoredLocationsOfLayout(layout);
  const runStarts = new Map<string, number>();
  // The unit of completion in the body is the top-level block. A paragraph
  // inside a table has ended in a prefix only when its whole table has: the
  // paragraph of one cell ends while the row goes on in another, and the
  // pages of the row are not settled until then. A table has ended when the
  // body has moved on to a later top-level block.
  let lastBodyBlock = -1;
  const bodyBlock = (key: string): { nested: boolean; index: number } | undefined => {
    if (!key.startsWith('body:')) return undefined;
    const path = key.slice(key.lastIndexOf(':') + 1).split('.');
    return { nested: path.length > 1, index: Number(path[0]) };
  };
  const reachedBlock = (key: string): void => {
    lastBodyBlock = Math.max(lastBodyBlock, bodyBlock(key)?.index ?? -1);
  };
  for (let pageIndex = 0; pageIndex < layout.pages.length; pageIndex += 1) {
    const page = pageGeometryIndex(layout, pageIndex, {
      collectTextRuns: false,
      collectTextRunSources: true,
      collectCompletedParagraphSources: true,
      collectDrawings: false,
    });
    /** The runs of the document that the page holds of a laid-out run. */
    const authoredRuns = (key: string, runIndex: number): readonly Pick<AuthoredRunPart, 'key' | 'runIndex'>[] => {
      if (!locations) return [{ key, runIndex }];
      const parts = locations.partsOf(key, runIndex);
      const run = joinedTextKey(key, runIndex);
      const range = page.joinedText.get(run);
      if (!range) return parts;
      const start = runStarts.get(run) ?? range.start;
      runStarts.set(run, start);
      return parts.filter(({ from, to }) => from < range.end - start && to > range.start - start);
    };
    for (const [key, pageIndices] of page.sourceRuns) {
      reachedBlock(key);
      const earlier = continuing.get(key);
      const held = page.completedParagraphSources.has(key) ? undefined : earlier ?? new Map<string, number>();
      if (held) continuing.set(key, held);
      for (const runIndex of pageIndices) for (const place of authoredRuns(key, runIndex)) {
        const indices = renderedRunIndex.get(place.key) ?? new Set<number>();
        if (!renderedRunIndex.has(place.key)) renderedRunIndex.set(place.key, indices);
        indices.add(place.runIndex);
        const pages = sourcePages.get(place.key);
        if (!pages) sourcePages.set(place.key, [pageIndex]);
        else if (pages.at(-1) !== pageIndex) pages.push(pageIndex);
        const run = joinedTextKey(place.key, place.runIndex);
        const previousPage = earlier?.get(run);
        if (previousPage !== undefined) {
          const bySource = splitRuns.get(place.key) ?? new Map<number, { continued: number[]; continues: number[] }>();
          if (!splitRuns.has(place.key)) splitRuns.set(place.key, bySource);
          const split = bySource.get(place.runIndex) ?? { continued: [], continues: [] };
          if (!bySource.has(place.runIndex)) bySource.set(place.runIndex, split);
          split.continued.push(pageIndex);
          split.continues.push(previousPage);
        }
        held?.set(run, pageIndex);
      }
    }
    for (const [key, pageIndices] of page.sourceTextRuns) {
      for (const runIndex of pageIndices) for (const place of authoredRuns(key, runIndex)) {
        const indices = textRunIndex.get(place.key) ?? new Set<number>();
        if (!textRunIndex.has(place.key)) textRunIndex.set(place.key, indices);
        indices.add(place.runIndex);
      }
    }
    for (const key of page.completedParagraphSources) {
      reachedBlock(key);
      completedSourceKeys.add(key);
      continuing.delete(key);
    }
  }
  const endedSourceKeys = new Set(completedSourceKeys);
  for (const key of endedSourceKeys) {
    const block = bodyBlock(key);
    if (block?.nested && block.index >= lastBodyBlock) completedSourceKeys.delete(key);
  }
  return Object.freeze({
    renderedRunIndex,
    textRunIndex,
    completedSourceKeys: locations?.endedParagraphs(completedSourceKeys) ?? completedSourceKeys,
    endedSourceKeys: locations?.endedParagraphs(endedSourceKeys) ?? endedSourceKeys,
    sourcePages,
    splitRuns,
  });
}

/** Index selectable drawings and inline image/chart placements in page paint order. */
export function elementGeometryForPage(
  layout: DocumentLayout,
  pageIndex: number,
): readonly ElementGeometry[] {
  const index = pageGeometryIndex(layout, pageIndex, {
    collectTextRuns: false,
    collectTextRunSources: false,
    collectDrawings: true,
  });
  const elements: ElementGeometry[] = [...index.drawings, ...index.inlineResources];
  elements.sort((left, right) => left.paintOrderIndex - right.paintOrderIndex ||
    left.sourceOrder - right.sourceOrder);
  return Object.freeze(elements);
}

/** Raster-backed resources that the completed page paint plan can reach. This
 * uses the same canonical projection as selection geometry, including page,
 * table, text-box, and anchored-drawing transforms, but intentionally ignores
 * clips so decode resolution remains conservative. */
export function rasterPaintOccurrencesForPage(
  layout: DocumentLayout,
  pageIndex: number,
): readonly RasterPaintOccurrence[] {
  return Object.freeze(pageGeometryIndex(layout, pageIndex, {
    collectTextRuns: false,
    collectTextRunSources: false,
    collectDrawings: false,
    collectRasterPaintOccurrences: true,
  }).rasterPaintOccurrences);
}
