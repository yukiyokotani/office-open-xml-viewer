import {
  boundedChartContextText,
  MAX_CHART_CONTEXT_TEXT_CHARACTERS,
} from '@silurus/ooxml-core/internal/chart-context';
import { inverseMapAffinePoint, mapAffinePoint } from './layout/affine.js';
import { authoredLocationsOfLayout } from './layout/authored-locations.js';
import { selectDocumentLayoutPage } from './layout/document-layout-variants.js';
import {
  elementGeometryForPage,
  type DrawingGeometry,
  type ElementGeometry,
} from './layout/text-index.js';
import { layoutViewServices, paintResourceRegistryOf } from './layout/runtime-state.js';
import { resourcePlacementOutline } from './layout/resource-outline.js';
import type {
  DeepReadonly,
  DrawingLayout,
  LayoutRect,
  LayoutServices,
  PaintNode,
  PaintResourceRegistry,
  PointPt,
  SourceRef,
} from './layout/types.js';
import type {
  DocxElementContext,
  DocxPagePoint,
  DocxSelectionSourceLocator,
} from './selection-context.js';
import { safeUtf16Prefix } from '@silurus/ooxml-core/internal/utf16-prefix';

export interface DocxElementContextOptions {
  readonly maxTextCharacters?: number;
  /** Select the same DATE/TIME layout variant used for rendering. */
  readonly currentDate?: Date | number;
  /** Select the same ECMA-376 §17.13.5 tracked-change layout variant used for
   *  rendering (see RenderPageOptions.showTrackedChanges), so hit-testing
   *  matches the visible geometry. */
  readonly showTrackedChanges?: boolean;
}

export interface SelectedDocxElementContextOptions extends DocxElementContextOptions {
  readonly defaultCurrentDateMs: number;
}

export const MAX_DOCX_ELEMENT_TEXT_CHARACTERS = MAX_CHART_CONTEXT_TEXT_CHARACTERS;
const DEFAULT_DOCX_ELEMENT_TEXT_CHARACTERS = 16_384;

/** One piece of element text; `beginsPart` starts a new line or text item,
 * joined to the previous part by a newline. */
interface TextPiece {
  readonly text: string;
  readonly beginsPart: boolean;
}

function boundedText(pieces: Iterable<TextPiece>, maxTextCharacters: number): {
  readonly text?: string;
  readonly truncated: boolean;
} {
  const chunks: string[] = [];
  let length = 0;
  let truncated = false;
  for (const { text: value, beginsPart } of pieces) {
    if (value.length === 0) continue;
    if (beginsPart && length > 0) {
      if (length >= maxTextCharacters) { truncated = true; break; }
      chunks.push('\n');
      length++;
    }
    const part = safeUtf16Prefix(value, Math.max(0, maxTextCharacters - length));
    chunks.push(part);
    length += part.length;
    if (part.length < value.length) { truncated = true; break; }
  }
  const text = chunks.join('');
  return { ...(text.length === 0 ? {} : { text }), truncated };
}

function* nodeText(node: DeepReadonly<PaintNode>): Iterable<TextPiece> {
  if (node.kind === 'paragraph') {
    // Placement by placement, so the text budget stops reading a long line
    // instead of joining it first; a line's first text begins a part.
    for (const line of node.lines) {
      let beginsPart = true;
      for (const placement of line.placements) {
        if (placement.kind !== 'text' || placement.optionalHyphenGlyph || !placement.text) continue;
        yield { text: placement.text, beginsPart };
        beginsPart = false;
      }
    }
    return;
  }
  if (node.kind === 'table') {
    for (const row of node.rows) {
      for (const cell of row.cells) {
        for (const block of cell.blocks) yield* nodeText(block.layout);
      }
    }
    return;
  }
  if (node.kind === 'note') {
    if (node.leading?.paragraph) yield* nodeText(node.leading.paragraph);
    for (const block of node.leading?.followingParagraphs ?? []) yield* nodeText(block);
    for (const block of node.story.blocks) yield* nodeText(block);
    if (node.trailing?.paragraph) yield* nodeText(node.trailing.paragraph);
    for (const block of node.trailing?.followingParagraphs ?? []) yield* nodeText(block);
  } else if (node.kind === 'textbox') {
    for (const block of node.story.blocks) yield* nodeText(block);
  }
}

function* shapeTextParts(geometry: DrawingGeometry): Iterable<TextPiece> {
  for (const command of geometry.drawing.commands) {
    if (command.kind === 'text' || command.kind === 'watermark-text') yield { text: command.text, beginsPart: true };
  }
  for (const textBox of geometry.textBoxes) yield* nodeText(textBox);
}

function normalizedMax(value: number | undefined): number {
  const requested = value ?? DEFAULT_DOCX_ELEMENT_TEXT_CHARACTERS;
  if (!Number.isFinite(requested) || requested < 0) {
    throw new RangeError('maxTextCharacters must be a finite non-negative number.');
  }
  return Math.min(MAX_DOCX_ELEMENT_TEXT_CHARACTERS, Math.floor(requested));
}

function sourceLocator(source: SourceRef): DocxSelectionSourceLocator {
  return {
    story: source.story,
    storyInstance: source.storyInstance,
    path: [...source.path],
  };
}

function geometryBounds(geometry: ElementGeometry): LayoutRect {
  return 'drawing' in geometry ? geometry.drawing.inkBounds : geometry.placement.bounds;
}

function mappedBounds(geometry: ElementGeometry): DocxElementContext['bounds'] {
  // An inline resource reports its visible (turned, line-clipped) outline.
  const outline = 'drawing' in geometry ? undefined : resourcePlacementOutline(geometry.placement);
  const bounds = geometryBounds(geometry);
  const corners = outline && outline.length > 0
    ? outline.map((point) => mapAffinePoint(geometry.pointToPage, point))
    : [
        mapAffinePoint(geometry.pointToPage, bounds),
        mapAffinePoint(geometry.pointToPage, { xPt: bounds.xPt + bounds.widthPt, yPt: bounds.yPt }),
        mapAffinePoint(geometry.pointToPage, { xPt: bounds.xPt, yPt: bounds.yPt + bounds.heightPt }),
        mapAffinePoint(geometry.pointToPage, {
          xPt: bounds.xPt + bounds.widthPt,
          yPt: bounds.yPt + bounds.heightPt,
        }),
      ];
  const left = Math.min(...corners.map((corner) => corner.xPt));
  const top = Math.min(...corners.map((corner) => corner.yPt));
  const right = Math.max(...corners.map((corner) => corner.xPt));
  const bottom = Math.max(...corners.map((corner) => corner.yPt));
  return { xPt: left, yPt: top, widthPt: right - left, heightPt: bottom - top };
}

function contains(rect: LayoutRect, point: PointPt): boolean {
  return point.xPt >= rect.xPt && point.xPt <= rect.xPt + rect.widthPt &&
    point.yPt >= rect.yPt && point.yPt <= rect.yPt + rect.heightPt;
}

function pointInPolygon(point: PointPt, vertices: readonly PointPt[]): boolean {
  let inside = false;
  for (let i = 0, j = vertices.length - 1; i < vertices.length; j = i++) {
    const a = vertices[i];
    const b = vertices[j];
    if (((a.yPt > point.yPt) !== (b.yPt > point.yPt)) &&
      point.xPt < (b.xPt - a.xPt) * (point.yPt - a.yPt) / (b.yPt - a.yPt) + a.xPt) {
      inside = !inside;
    }
  }
  return inside;
}

/** Boundary points count as inside, as for the rectangle test. */
function onOutline(point: PointPt, vertices: readonly PointPt[]): boolean {
  return vertices.some((a, index) => {
    const b = vertices[(index + 1) % vertices.length]!;
    const cross = (b.xPt - a.xPt) * (point.yPt - a.yPt) - (b.yPt - a.yPt) * (point.xPt - a.xPt);
    return Math.abs(cross) <= 1e-9 * Math.max(1, Math.hypot(b.xPt - a.xPt, b.yPt - a.yPt))
      && point.xPt >= Math.min(a.xPt, b.xPt) - 1e-9 && point.xPt <= Math.max(a.xPt, b.xPt) + 1e-9
      && point.yPt >= Math.min(a.yPt, b.yPt) - 1e-9 && point.yPt <= Math.max(a.yPt, b.yPt) + 1e-9;
  });
}

/** A clip contains a point half-open, [left, right) x [top, bottom), so a
 * clip without area contains none and two adjoining clips share no edge. */
function clipContains(rect: LayoutRect, point: PointPt): boolean {
  return rect.widthPt > 0 && rect.heightPt > 0
    && point.xPt >= rect.xPt && point.xPt < rect.xPt + rect.widthPt
    && point.yPt >= rect.yPt && point.yPt < rect.yPt + rect.heightPt;
}

function containsDrawing(drawing: DrawingLayout, local: PointPt): boolean {
  if (!contains(drawing.inkBounds, local)) return false;
  if (!drawing.clip) return true;
  return drawing.clip.kind === 'rect'
    ? contains(drawing.clip.rect, local)
    : pointInPolygon(local, drawing.clip.points);
}

function containsElement(
  geometry: ElementGeometry,
  pagePoint: PointPt,
  local: PointPt,
): boolean {
  for (const clip of geometry.clips) {
    const clipPoint = inverseMapAffinePoint(clip.pointToPage, pagePoint);
    if (!clipPoint || !(clip.rects ?? [clip.bounds]).some((rect) => clipContains(rect, clipPoint))) return false;
  }
  if ('drawing' in geometry) return containsDrawing(geometry.drawing, local);
  const outline = resourcePlacementOutline(geometry.placement);
  return outline.length > 2 && (pointInPolygon(local, outline) || onOutline(local, outline));
}

function resourceCommand(
  drawing: DrawingLayout,
  kind: 'chart' | 'image',
): Extract<DrawingLayout['commands'][number], { kind: 'resource' }> | undefined {
  return drawing.commands.find((command): command is Extract<
    DrawingLayout['commands'][number], { kind: 'resource' }
  > => command.kind === 'resource' && command.resourceKind === kind);
}

function drawingType(drawing: DrawingLayout): DocxElementContext['elementType'] | null {
  if (resourceCommand(drawing, 'chart')) return 'chart';
  if (drawing.commands.some((command) => command.kind === 'drawingml-shape' ||
    command.kind === 'drawingml-image-fill' || command.kind === 'fill-rect' ||
    command.kind === 'stroke-rect' || command.kind === 'text' ||
    command.kind === 'watermark-text')) return 'shape';
  if (resourceCommand(drawing, 'image')) return 'image';
  return null;
}

function contextForElement(
  layout: Parameters<typeof elementGeometryForPage>[0],
  geometry: ElementGeometry,
  pageIndex: number,
  elementIndex: number,
  point: DocxPagePoint,
  registry: PaintResourceRegistry,
  maxTextCharacters: number,
  bounds: DocxElementContext['bounds'] = mappedBounds(geometry),
): DocxElementContext | null {
  const elementType = 'drawing' in geometry
    ? drawingType(geometry.drawing)
    : geometry.placement.resourceKind;
  if (!elementType) return null;
  let text: string | undefined;
  let truncated = false;
  let mimeType: string | undefined;
  let seriesCount: number | undefined;
  if (elementType === 'chart') {
    const resourceKey = 'drawing' in geometry
      ? resourceCommand(geometry.drawing, 'chart')!.resourceKey
      : geometry.placement.resourceKey;
    const descriptor = registry.resolve(resourceKey, 'chart');
    const bounded = boundedChartContextText(descriptor.model, maxTextCharacters);
    text = bounded.text;
    truncated = bounded.truncated;
    seriesCount = descriptor.model.series.length;
  } else if (elementType === 'image') {
    const resourceKey = 'drawing' in geometry
      ? resourceCommand(geometry.drawing, 'image')!.resourceKey
      : geometry.placement.resourceKey;
    // Keyed lookup: a page enumeration resolves every picture, so a scan of
    // the registry per picture would cost pictures x resources.
    const descriptor: object = registry.resolve(resourceKey, 'image');
    if (!('mimeType' in descriptor)) throw new Error(`Unknown image paint resource: ${resourceKey}`);
    mimeType = (descriptor as { readonly mimeType: string }).mimeType;
  } else {
    const bounded = boundedText(shapeTextParts(geometry as DrawingGeometry), maxTextCharacters);
    text = bounded.text;
    truncated = bounded.truncated;
  }
  const source = 'drawing' in geometry ? geometry.drawing.source : geometry.source;
  return {
    format: 'docx',
    kind: 'element',
    pageIndex,
    elementIndex,
    elementType,
    point: { ...point },
    bounds,
    source: sourceLocator(authoredLocationsOfLayout(layout)?.locatePath(source) ?? source),
    ...(text === undefined ? {} : { text }),
    ...(mimeType === undefined ? {} : { mimeType }),
    ...(seriesCount === undefined ? {} : { seriesCount }),
    truncated,
    truncationReasons: truncated ? ['text'] : [],
    textCharacters: text?.length ?? 0,
    maxTextCharacters,
  };
}

export function hitTestDocxElementContext(
  layout: Parameters<typeof elementGeometryForPage>[0],
  pageIndex: number,
  point: DocxPagePoint,
  registry: PaintResourceRegistry,
  options: DocxElementContextOptions = {},
): DocxElementContext | null {
  if (!Number.isFinite(point.xPt) || !Number.isFinite(point.yPt)) {
    throw new RangeError('DOCX hit-test point must contain finite page coordinates.');
  }
  const maxTextCharacters = normalizedMax(options.maxTextCharacters);
  const elements = elementGeometryForPage(layout, pageIndex);
  for (let index = elements.length - 1; index >= 0; index--) {
    const geometry = elements[index];
    const local = inverseMapAffinePoint(geometry.pointToPage, point);
    if (!local || !containsElement(geometry, point, local)) continue;
    const context = contextForElement(
      layout, geometry, pageIndex, index, point, registry, maxTextCharacters,
    );
    if (context) return context;
  }
  return null;
}

/** Every image, chart and shape occurrence of the page in paint order: the
 * same geometry hit testing walks backward (elementGeometryForPage), walked
 * forward, so overlapping and fully covered occurrences are all reported and
 * `elementIndex` matches the hit-test context of the same occurrence. Each
 * context has the bounds hit testing reports (mappedBounds: a drawing's ink
 * bounds; an inline resource's visible outline, turned and line-clipped)
 * and `point` at their centre. Enclosing story or cell clips are not applied
 * to the bounds, so a clipped occurrence can still be listed. */
export function collectDocxElementContexts(
  layout: Parameters<typeof elementGeometryForPage>[0],
  pageIndex: number,
  registry: PaintResourceRegistry,
  options: DocxElementContextOptions = {},
): DocxElementContext[] {
  const maxTextCharacters = normalizedMax(options.maxTextCharacters);
  return elementGeometryForPage(layout, pageIndex).flatMap((geometry, index) => {
    // A picture its line clip removes entirely paints nothing and hit testing
    // never reaches it (containsElement); skip it, keeping the geometry index
    // as elementIndex so the other contexts match hit testing.
    if (!('drawing' in geometry) && resourcePlacementOutline(geometry.placement).length <= 2) return [];
    const bounds = mappedBounds(geometry);
    const point = {
      xPt: bounds.xPt + bounds.widthPt / 2,
      yPt: bounds.yPt + bounds.heightPt / 2,
    };
    const context = contextForElement(
      layout, geometry, pageIndex, index, point, registry, maxTextCharacters, bounds,
    );
    return context ? [context] : [];
  });
}

/** Select the exact layout variant used by paint, then enumerate its occurrences. */
export function collectSelectedDocxElementContexts(
  services: LayoutServices,
  pageIndex: number,
  options: SelectedDocxElementContextOptions,
): DocxElementContext[] {
  const selected = selectDocumentLayoutPage(services, {
    currentDate: options.currentDate,
    defaultCurrentDateMs: options.defaultCurrentDateMs,
    showTrackedChanges: options.showTrackedChanges,
  }, pageIndex);
  return collectDocxElementContexts(selected.layout, pageIndex, paintResourceRegistryOf(layoutViewServices(services, options.showTrackedChanges)), options);
}

/** Select the exact layout variant used by paint, then hit-test its drawings. */
export function hitTestSelectedDocxElementContext(
  services: LayoutServices,
  pageIndex: number,
  point: DocxPagePoint,
  options: SelectedDocxElementContextOptions,
): DocxElementContext | null {
  const selected = selectDocumentLayoutPage(services, {
    currentDate: options.currentDate,
    defaultCurrentDateMs: options.defaultCurrentDateMs,
    showTrackedChanges: options.showTrackedChanges,
  }, pageIndex);
  return hitTestDocxElementContext(
    selected.layout,
    pageIndex,
    point,
    paintResourceRegistryOf(layoutViewServices(services, options.showTrackedChanges)),
    options,
  );
}

export function limitDocxElementContext(
  context: DocxElementContext,
  requestedMaxTextCharacters: number | undefined,
): DocxElementContext {
  const maxTextCharacters = normalizedMax(requestedMaxTextCharacters);
  const text = context.text === undefined
    ? undefined
    : safeUtf16Prefix(context.text, maxTextCharacters);
  const truncated = context.truncated ||
    (context.text !== undefined && text!.length < context.text.length);
  return {
    ...structuredClone(context),
    ...(text === undefined ? {} : { text }),
    truncated,
    truncationReasons: truncated ? ['text'] : [],
    textCharacters: text?.length ?? 0,
    maxTextCharacters,
  };
}
