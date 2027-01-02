import {
  boundedChartContextText,
  MAX_CHART_CONTEXT_TEXT_CHARACTERS,
} from '@silurus/ooxml-core/internal/chart-context';
import { CONNECTOR_PRESETS, createAuxCanvas } from '@silurus/ooxml-core';
import type {
  ShapeInfo,
  ViewportRange,
  Worksheet,
} from './types.js';
import { HEADER_H, HEADER_W, getGridGeometryForWorksheet } from './renderer.js';
import { hitSpreadsheetShapeStroke } from './render/shape.js';
import { sheetAnchoredRectX } from './render/sheet-position.js';
import type { CellAnchorSizeFacts } from './internal/cell-anchor-geometry.js';
import { resolveWorksheetAnchorRect } from './internal/initial-anchor-sizes.js';
import { drawingsInPaintOrder, type AnchoredDrawing } from './internal/drawing-order.js';
import { drawingPanes, type DrawingPane } from './internal/drawing-panes.js';
import { inverseImageTransformPoint, rotatedImageBounds } from './internal/image-anchor-transform.js';
import type { GridAxisGeometry } from './internal/grid-axis-geometry.js';
import type { XlsxElementContext } from './selection.js';
import { safeUtf16Prefix } from '@silurus/ooxml-core/internal/utf16-prefix';

type CellAnchorLike = CellAnchorSizeFacts;

export interface XlsxElementHitViewport {
  readonly width: number;
  readonly height: number;
  readonly cellScale: number;
  readonly viewport: ViewportRange;
  /** Render-local offsets inside the first visible row/column, in logical px. */
  readonly scrollOffsetX: number;
  readonly scrollOffsetY: number;
  readonly freezeRows: number;
  readonly freezeCols: number;
}

interface AnchoredRectContext extends DrawingPane {
  /** Projection whose bound prepared-initial reference (if any) sizes anchors. */
  readonly worksheet: Worksheet;
  readonly colAxis: GridAxisGeometry;
  readonly rowAxis: GridAxisGeometry;
  readonly scale: number;
  readonly rtl: boolean;
  readonly canvasWidth: number;
}

interface CanvasRect {
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
}

export interface XlsxElementOutlineProjection {
  readonly rect: CanvasRect;
  readonly clip: CanvasRect;
  readonly rotation: number;
}

function anchoredCanvasRect(
  anchor: CellAnchorLike, context: AnchoredRectContext, allowLine = false,
): CanvasRect | null {
  // Same resolver as paint and culling, so hit/outline match the painted rect.
  const sheet = resolveWorksheetAnchorRect(
    context.worksheet, anchor, context.colAxis, context.rowAxis, context.scale,
  );
  const { width, height } = sheet;
  if (!(width >= 0 && height >= 0 && (width > 0 || height > 0))) return null;
  if (!allowLine && (width === 0 || height === 0)) return null;
  const scrollOriginX = context.colAxis.offsetOf(context.startCol);
  const scrollOriginY = context.rowAxis.offsetOf(context.startRow);
  const logicalX = context.scrollAreaX + (sheet.x - scrollOriginX) - context.scrollOffsetX;
  return {
    x: sheetAnchoredRectX(logicalX, width, context.canvasWidth, context.rtl),
    y: context.scrollAreaY + (sheet.y - scrollOriginY) - context.scrollOffsetY,
    width,
    height,
  };
}

function pointInRect(point: Readonly<{ x: number; y: number }>, rect: CanvasRect): boolean {
  return point.x >= rect.x && point.x <= rect.x + rect.width &&
    point.y >= rect.y && point.y <= rect.y + rect.height;
}

function intersectsClip(rect: CanvasRect, context: AnchoredRectContext): boolean {
  const clipX = sheetAnchoredRectX(
    context.scrollAreaX,
    context.scrollAreaW,
    context.canvasWidth,
    context.rtl,
  );
  return rect.x + rect.width >= clipX && rect.x <= clipX + context.scrollAreaW &&
    rect.y + rect.height >= context.scrollAreaY && rect.y <= context.scrollAreaY + context.scrollAreaH;
}

function pointInClip(point: Readonly<{ x: number; y: number }>, context: AnchoredRectContext): boolean {
  const clipX = sheetAnchoredRectX(
    context.scrollAreaX,
    context.scrollAreaW,
    context.canvasWidth,
    context.rtl,
  );
  return point.x >= clipX && point.x <= clipX + context.scrollAreaW &&
    point.y >= context.scrollAreaY && point.y <= context.scrollAreaY + context.scrollAreaH;
}

/** One context for each pane that shows drawings, as paint draws them. */
function anchoredContextsForViewport(
  worksheet: Worksheet,
  viewport: XlsxElementHitViewport,
): AnchoredRectContext[] {
  const geometry = getGridGeometryForWorksheet(worksheet);
  const scale = viewport.cellScale;
  const { col: colAxis, row: rowAxis } = geometry.axesAtScale(scale);
  const headerW = Math.round(HEADER_W * scale);
  const headerH = Math.round(HEADER_H * scale);
  const frozenColBands = colAxis.bandsToCover(
    1, viewport.freezeCols, Math.max(0, viewport.width - headerW),
  );
  const frozenRowBands = rowAxis.bandsToCover(
    1, viewport.freezeRows, Math.max(0, viewport.height - headerH),
  );
  const frozenW = frozenColBands.reduce((sum, band) => sum + band.size, 0);
  const frozenH = frozenRowBands.reduce((sum, band) => sum + band.size, 0);
  return drawingPanes({
    startRow: viewport.viewport.row,
    startCol: viewport.viewport.col,
    scrollOffsetX: viewport.scrollOffsetX * scale,
    scrollOffsetY: viewport.scrollOffsetY * scale,
    headerW,
    headerH,
    frozenW,
    frozenH,
    canvasW: viewport.width,
    canvasH: viewport.height,
  }).map((pane) => ({
    ...pane,
    worksheet,
    colAxis,
    rowAxis,
    scale,
    rtl: worksheet.rightToLeft === true,
    canvasWidth: viewport.width,
  }));
}

/** Project retained object focus into the same clipped canvas geometry used by
 * hit testing: one outline for each pane that shows part of the object. */
export function projectXlsxElementContext(
  worksheet: Worksheet,
  context: XlsxElementContext,
  viewport: XlsxElementHitViewport,
): XlsxElementOutlineProjection[] {
  return anchoredContextsForViewport(worksheet, viewport)
    .map((geometry) => projectIntoPane(worksheet, context, geometry))
    .filter((projection) => projection !== null);
}

function projectIntoPane(
  worksheet: Worksheet,
  context: XlsxElementContext,
  geometry: AnchoredRectContext,
): XlsxElementOutlineProjection | null {
  let anchor: CellAnchorLike | undefined;
  let rotation = 0;
  if (context.elementType === 'chart') anchor = worksheet.charts[context.elementIndex];
  else if (context.elementType === 'image') {
    const image = worksheet.images[context.elementIndex];
    anchor = image;
    rotation = image?.rotation ?? 0;
  } else {
    anchor = (worksheet.shapeGroups ?? [])[context.elementIndex];
  }
  if (!anchor) return null;
  let rect = anchoredCanvasRect(anchor, geometry, context.elementType === 'shape');
  if (!rect) return null;
  if (context.elementType === 'shape') {
    const group = (worksheet.shapeGroups ?? [])[context.elementIndex];
    const shape = context.shapeIndex === undefined ? undefined : group?.shapes[context.shapeIndex];
    if (shape) {
      rect = {
        x: rect.x + shape.x * rect.width,
        y: rect.y + shape.y * rect.height,
        width: shape.w * rect.width,
        height: shape.h * rect.height,
      };
      rotation = shape.rot;
    }
  }
  if (!intersectsClip(rotatedImageBounds(rect, rotation), geometry)) return null;
  const clipX = sheetAnchoredRectX(
    geometry.scrollAreaX,
    geometry.scrollAreaW,
    geometry.canvasWidth,
    geometry.rtl,
  );
  return {
    rect,
    clip: {
      x: clipX,
      y: geometry.scrollAreaY,
      width: geometry.scrollAreaW,
      height: geometry.scrollAreaH,
    },
    rotation,
  };
}

function anchorLocator(anchor: CellAnchorLike): XlsxElementContext['anchor'] {
  return {
    from: {
      row: anchor.fromRow + 1,
      col: anchor.fromCol + 1,
      offsetX: anchor.fromColOff,
      offsetY: anchor.fromRowOff,
    },
    to: {
      row: anchor.toRow + 1,
      col: anchor.toCol + 1,
      offsetX: anchor.toColOff,
      offsetY: anchor.toRowOff,
    },
  };
}

function shapeText(shape: ShapeInfo, maxTextCharacters: number): {
  text?: string;
  truncated: boolean;
  textCharacters: number;
} {
  if (!shape.text) return { truncated: false, textCharacters: 0 };
  const chunks: string[] = [];
  let length = 0;
  let truncated = false;
  for (const [paragraphIndex, paragraph] of shape.text.paragraphs.entries()) {
    if (paragraphIndex > 0) {
      if (length >= maxTextCharacters) { truncated = true; break; }
      chunks.push('\n');
      length++;
    }
    for (const run of paragraph.runs) {
      const value = run.type === 'text' ? run.text : run.type === 'break' ? '\n' : '[equation]';
      const part = safeUtf16Prefix(value, Math.max(0, maxTextCharacters - length));
      chunks.push(part);
      length += part.length;
      if (part.length < value.length) { truncated = true; break; }
    }
    if (truncated) break;
  }
  return { text: chunks.join(''), truncated, textCharacters: length };
}

function baseContext(
  worksheet: Worksheet,
  sheetIndex: number,
  elementType: XlsxElementContext['elementType'],
  elementIndex: number,
  anchor: CellAnchorLike,
  text: string | undefined,
  truncated: boolean,
  maxTextCharacters: number,
): XlsxElementContext {
  return {
    format: 'xlsx',
    kind: 'element',
    sheetIndex,
    sheetName: worksheet.name,
    elementType,
    elementIndex,
    anchor: anchorLocator(anchor),
    ...(text === undefined ? {} : { text }),
    truncated,
    truncationReasons: truncated ? ['text'] : [],
    textCharacters: text?.length ?? 0,
    maxTextCharacters,
  };
}

type DrawingOf<Kind extends AnchoredDrawing['kind']> = Extract<AnchoredDrawing, { kind: Kind }>;

function hitChart(
  worksheet: Worksheet,
  sheetIndex: number,
  { index, anchor }: DrawingOf<'chart'>,
  point: Readonly<{ x: number; y: number }>,
  context: AnchoredRectContext,
  maxTextCharacters: number,
): XlsxElementContext | null {
  const rect = anchoredCanvasRect(anchor, context);
  if (!rect || !intersectsClip(rect, context) || !pointInRect(point, rect)) return null;
  const bounded = boundedChartContextText(anchor.chart, maxTextCharacters);
  return {
    ...baseContext(
      worksheet, sheetIndex, 'chart', index, anchor,
      bounded.text, bounded.truncated, bounded.maxTextCharacters,
    ),
    seriesCount: anchor.chart.series.length,
  };
}

let strokeHitContext: CanvasRenderingContext2D | undefined;

/** Whether a shape shows nothing but its line: a connector, or an outline
 * without fill and text. What lies inside it is seen, so a click there is for
 * that. */
function isOutlineOnly(shape: ShapeInfo): boolean {
  const { geom } = shape;
  const name = geom.type === 'preset' ? geom.name.toLowerCase() : '';
  if (shape.isConnector || CONNECTOR_PRESETS.has(name) || name === 'lineinv') return true;
  return geom.type !== 'image' && !shape.fill && !shape.fillColor
    && !shape.text?.paragraphs.some(({ runs }) => runs.some((run) => run.type === 'math'
      || (run.type === 'text' && run.text.trim() !== '')));
}

function hitShape(
  worksheet: Worksheet,
  sheetIndex: number,
  { index, anchor, shapeIndex, shape }: DrawingOf<'shape'>,
  point: Readonly<{ x: number; y: number }>,
  context: AnchoredRectContext,
  maxTextCharacters: number,
): XlsxElementContext | null {
  const rect = anchoredCanvasRect(anchor, context, true);
  if (!rect) return null;
  const shapeRect = {
    x: rect.x + shape.x * rect.width,
    y: rect.y + shape.y * rect.height,
    width: shape.w * rect.width,
    height: shape.h * rect.height,
  };
  const local = inverseImageTransformPoint(point, shapeRect, shape.rot, shape.flipH, shape.flipV);
  if (isOutlineOnly(shape)) {
    if (!shape.strokeColor || !(shape.strokeWidth > 0)) return null;
    strokeHitContext ??= (createAuxCanvas(1, 1)?.getContext('2d') ?? undefined) as CanvasRenderingContext2D | undefined;
    const hit = strokeHitContext
      ? hitSpreadsheetShapeStroke(
        strokeHitContext, shape, shapeRect.width, shapeRect.height, context.scale,
        local.x - shapeRect.x, local.y - shapeRect.y,
      )
      : pointInRect(local, shapeRect);
    if (!hit) return null;
  } else if (rect.width === 0 || rect.height === 0 || !pointInRect(local, shapeRect)) return null;
  const bounded = shapeText(shape, maxTextCharacters);
  return {
    ...baseContext(
      worksheet, sheetIndex, 'shape', index, anchor,
      bounded.text, bounded.truncated, maxTextCharacters,
    ),
    shapeIndex,
    shapeCount: anchor.shapes.length,
    ...(shape.geom.type === 'image' ? { mimeType: shape.geom.mimeType } : {}),
  };
}

function hitImage(
  worksheet: Worksheet,
  sheetIndex: number,
  { index, anchor }: DrawingOf<'image'>,
  point: Readonly<{ x: number; y: number }>,
  context: AnchoredRectContext,
  maxTextCharacters: number,
): XlsxElementContext | null {
  const rect = anchoredCanvasRect(anchor, context);
  if (!rect) return null;
  const bounds = rotatedImageBounds(rect, anchor.rotation);
  if (!intersectsClip(bounds, context)) return null;
  const local = inverseImageTransformPoint(
    point, rect, anchor.rotation, anchor.flipH, anchor.flipV,
  );
  if (!pointInRect(local, rect)) return null;
  return {
    ...baseContext(worksheet, sheetIndex, 'image', index, anchor, undefined, false, maxTextCharacters),
    mimeType: anchor.svgImagePath ? 'image/svg+xml' : anchor.mimeType,
  };
}

/** Hit-test only on demand (normally pointerup): no per-frame spatial index. */
export function hitTestXlsxElementContext(
  worksheet: Worksheet,
  sheetIndex: number,
  point: Readonly<{ x: number; y: number }>,
  viewport: XlsxElementHitViewport,
  requestedMaxTextCharacters = MAX_CHART_CONTEXT_TEXT_CHARACTERS,
): XlsxElementContext | null {
  if (!Number.isFinite(point.x) || !Number.isFinite(point.y)) {
    throw new RangeError('XLSX hit-test point must contain finite coordinates.');
  }
  if (!Number.isFinite(requestedMaxTextCharacters) || requestedMaxTextCharacters < 0) {
    throw new RangeError('maxTextCharacters must be a finite non-negative number.');
  }
  const maxTextCharacters = Math.min(
    MAX_CHART_CONTEXT_TEXT_CHARACTERS,
    Math.floor(requestedMaxTextCharacters),
  );
  const topDown = drawingsInPaintOrder(worksheet).reverse();
  for (const context of anchoredContextsForViewport(worksheet, viewport)) {
    if (!pointInClip(point, context)) continue;
    for (const drawing of topDown) {
      const hit = drawing.kind === 'chart'
        ? hitChart(worksheet, sheetIndex, drawing, point, context, maxTextCharacters)
        : drawing.kind === 'shape'
          ? hitShape(worksheet, sheetIndex, drawing, point, context, maxTextCharacters)
          : hitImage(worksheet, sheetIndex, drawing, point, context, maxTextCharacters);
      if (hit) return hit;
    }
  }
  return null;
}

export function limitXlsxElementContext(
  context: XlsxElementContext,
  requestedMaxTextCharacters: number | undefined,
): XlsxElementContext {
  const requested = requestedMaxTextCharacters ?? context.maxTextCharacters;
  if (!Number.isFinite(requested) || requested < 0) {
    throw new RangeError('maxTextCharacters must be a finite non-negative number.');
  }
  const maxTextCharacters = Math.min(
    MAX_CHART_CONTEXT_TEXT_CHARACTERS,
    Math.floor(requested),
  );
  const text = context.text === undefined
    ? undefined
    : safeUtf16Prefix(context.text, maxTextCharacters);
  const truncated = context.truncated || (context.text !== undefined && text!.length < context.text.length);
  return {
    ...structuredClone(context),
    ...(text === undefined ? {} : { text }),
    truncated,
    truncationReasons: truncated ? ['text'] : [],
    textCharacters: text?.length ?? 0,
    maxTextCharacters,
  };
}
