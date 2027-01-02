/** Shape fills: gradients, hatches and picture fills. */
import { createAuxCanvas, PT_TO_PX, resolveFill } from '@silurus/ooxml-core';
import type { ShapeInfo, ShapeHatchFill, ShapeImageFill } from '../types.js';
import { appendSpreadsheetShapeOutline } from './shape-path.js';

/** Excel's printed DrawingML pattern stays on the page axes through shape
 * rotation, reflection and a rotated group. The fill itself is phased from
 * the unrotated shape anchor. Counter-transform only the pattern coordinates;
 * the shape geometry continues to follow the authored transform. The six
 * baseline/rotation/flip/group controls all exported an axis-aligned 8 pt PDF
 * tile, including the rotated and reflected cases. */
export function axisAlignedPatternTransform(
  shape: ShapeInfo,
  width: number,
  height: number,
): DOMMatrix2DInit | undefined {
  if (shape.rot === 0 && !shape.flipH && !shape.flipV) return undefined;
  const angle = shape.rot * Math.PI / 180;
  const cosine = Math.cos(angle);
  const sine = Math.sin(angle);
  const fx = shape.flipH ? -1 : 1;
  const fy = shape.flipV ? -1 : 1;
  // Inverse of the local centre rotation/reflection used by drawShape.
  const a = fx * cosine;
  const b = -fy * sine;
  const c = fx * sine;
  const d = fy * cosine;
  const cx = width / 2;
  const cy = height / 2;
  return { a, b, c, d, e: cx - a * cx - c * cy, f: cy - b * cx - d * cy };
}

/** Resolve once per shape, including all fill-bearing custom subpaths. */
export function resolveSpreadsheetShapeFill(
  ctx: CanvasRenderingContext2D,
  shape: ShapeInfo,
  width: number,
  height: number,
  cs: number,
  loadedImages?: Map<string, CanvasImageSource | null>,
): ReturnType<typeof resolveFill> {
  // A hatch has no fill style: `fillShape` strokes its lines in the path.
  if (shape.fill?.fillType === 'hatch') return null;
  if (shape.fill?.fillType === 'image') {
    return resolveImageShapeFill(ctx, shape.fill, width, height, cs, loadedImages);
  }
  const fill = shape.fill ?? (shape.fillColor
    ? { fillType: 'solid' as const, color: shape.fillColor }
    : null);
  // Excel's direct PDF export uses the same 8 pt tile artwork and cell size
  // as PowerPoint, but its print pattern matrix starts at each shape's X and
  // an 8 pt grid measured from the PDF page bottom. The sheet viewer has no
  // print-page origin, so its phase is anchored to this local shape frame.
  // One point is 4/3 CSS pixels at native zoom; cellScale changes the sheet
  // coordinate system without an additional canvas scale for shape painting.
  return resolveFill(
    fill, ctx, 0, 0, width, height, shape.rot, PT_TO_PX * cs,
    axisAlignedPatternTransform(shape, width, height),
    (target, x, y, w, h) => appendSpreadsheetShapeOutline(target, shape, x, y, w, h),
  );
}

/** Hatch lines closer than this many device pixels merge into one tone. */
const HATCH_MIN_DEVICE_SPACING = 2;
/** Guard on the lines of one hatch family where the context cannot report
 *  its transform (then the shape box, not the visible canvas, is covered). */
const MAX_HATCH_LINES = 16_384;

/** The part of the local box `[0, width] × [0, height]` on the canvas, in
 *  local coordinates, and the context's device pixels per local unit. */
function visibleLocalBox(
  ctx: CanvasRenderingContext2D,
  width: number,
  height: number,
): { box: [number, number, number, number]; unit: number } {
  const box: [number, number, number, number] = [Math.min(0, width), Math.min(0, height), Math.max(0, width), Math.max(0, height)];
  const transform = typeof ctx.getTransform === 'function' ? ctx.getTransform() : null;
  const canvas = ctx.canvas as { width?: number; height?: number } | undefined;
  if (!transform || !canvas?.width || !canvas.height) return { box, unit: 1 };
  const { a, b, c, d, e, f } = transform;
  const det = a * d - b * c;
  const unit = Math.sqrt(Math.abs(det));
  if (!Number.isFinite(unit) || unit === 0) return { box, unit: 1 };
  // Device corners mapped back through the inverse 2D affine transform.
  const corners = [[0, 0], [canvas.width, 0], [0, canvas.height], [canvas.width, canvas.height]]
    .map(([x, y]) => ({
      x: (d * (x - e) - c * (y - f)) / det,
      y: (a * (y - f) - b * (x - e)) / det,
    }));
  const xs = corners.map(p => p.x);
  const ys = corners.map(p => p.y);
  return {
    box: [
      Math.max(box[0], Math.min(...xs)), Math.max(box[1], Math.min(...ys)),
      Math.min(box[2], Math.max(...xs)), Math.min(box[3], Math.max(...ys)),
    ],
    unit,
  };
}

/**
 * Paint an OpenDocument hatch (ODF 1.3 Part 3 §16.42 `draw:hatch`) into
 * the current path: the optional background, then line families
 * `distancePt` apart, the first rotated `angle` degrees counter-clockwise
 * from the horizontal, a `double` hatch adding the perpendicular family
 * and a `triple` hatch also the family 45° further counter-clockwise: the
 * geometry LibreOffice draws (the reader records how it differs from the
 * wording of §19.209 / §19.218.3). The lines are stroked directly inside the path's clip, over
 * the visible part of the shape only, and never closer than
 * {@link HATCH_MIN_DEVICE_SPACING} device pixels: the work and memory are
 * bounded by the canvas size, whatever the authored spacing and zoom. The
 * current path is left intact for the stroke that follows.
 */
function paintHatchFill(
  ctx: CanvasRenderingContext2D,
  fill: ShapeHatchFill,
  width: number,
  height: number,
  cs: number,
  fillRule: CanvasFillRule,
): boolean {
  if (fill.background) {
    ctx.fillStyle = fill.background;
    ctx.fill(fillRule);
  }
  const { box: [x0, y0, x1, y1], unit } = visibleLocalBox(ctx, width, height);
  if (!(x1 > x0 && y1 > y0)) return true;
  const authored = fill.distancePt * PT_TO_PX * cs;
  const extent = Math.hypot(x1 - x0, y1 - y0);
  const period = Math.max(
    Number.isFinite(authored) && authored > 0 ? authored : 0,
    HATCH_MIN_DEVICE_SPACING / unit,
    extent / MAX_HATCH_LINES,
  );
  const axis = (-fill.angle * Math.PI) / 180;
  const families = [axis];
  if (fill.lines >= 2) families.push(axis + Math.PI / 2);
  if (fill.lines >= 3) families.push(axis - Math.PI / 4);
  const corners = [[x0, y0], [x1, y0], [x0, y1], [x1, y1]];
  const lineWidth = Math.max(1, cs);
  ctx.save();
  ctx.clip(fillRule);
  ctx.fillStyle = fill.color;
  for (const angle of families) {
    const dx = Math.cos(angle);
    const dy = Math.sin(angle);
    // In the family's frame (x along the lines), line k lies at y = k ·
    // period; x spans the visible box. Each line is a thin filled rect:
    // `fillRect` leaves the current path intact for the stroke after.
    const along = corners.map(([x, y]) => x * dx + y * dy);
    const across = corners.map(([x, y]) => -x * dy + y * dx);
    const tMin = Math.min(...along);
    const tMax = Math.max(...along);
    const first = Math.ceil(Math.min(...across) / period);
    const last = Math.floor(Math.max(...across) / period);
    ctx.save();
    ctx.rotate(angle);
    for (let k = first; k <= last; k++) {
      ctx.fillRect(tMin, k * period - lineWidth / 2, tMax - tMin, lineWidth);
    }
    ctx.restore();
  }
  ctx.restore();
  return true;
}

/**
 * Paint a hatch at `alpha` into the current path. The opacity is of the
 * whole fill (ODF §20.152), not of each line: crossings and the background
 * under the lines must not show through twice, so the hatch is painted
 * opaque on a layer the size of the shape's visible part and the layer is
 * drawn once at `alpha`. Returns false where no layer can be made (the
 * caller then paints the lines at `alpha` directly); the current path is
 * left intact.
 */
function paintTranslucentHatchFill(
  ctx: CanvasRenderingContext2D,
  fill: ShapeHatchFill,
  width: number,
  height: number,
  cs: number,
  alpha: number,
  fillRule: CanvasFillRule,
): boolean {
  const transform = typeof ctx.getTransform === 'function' ? ctx.getTransform() : null;
  if (!transform || typeof ctx.drawImage !== 'function') return false;
  const { box: [x0, y0, x1, y1] } = visibleLocalBox(ctx, width, height);
  if (!(x1 > x0 && y1 > y0)) return true;
  const { a, b, c, d, e, f } = transform;
  const corners = [[x0, y0], [x1, y0], [x0, y1], [x1, y1]]
    .map(([x, y]) => [a * x + c * y + e, b * x + d * y + f]);
  const left = Math.floor(Math.min(...corners.map(p => p[0])));
  const top = Math.floor(Math.min(...corners.map(p => p[1])));
  const layerWidth = Math.ceil(Math.max(...corners.map(p => p[0]))) - left;
  const layerHeight = Math.ceil(Math.max(...corners.map(p => p[1]))) - top;
  if (![left, top, layerWidth, layerHeight].every(Number.isFinite)) return false;
  if (!(layerWidth > 0 && layerHeight > 0)) return true;
  const layer = createAuxCanvas(layerWidth, layerHeight);
  const layerCtx = layer?.getContext('2d') as CanvasRenderingContext2D | null | undefined;
  if (!layer || !layerCtx) return false;
  layerCtx.setTransform(a, b, c, d, e - left, f - top);
  layerCtx.beginPath();
  layerCtx.rect(x0, y0, x1 - x0, y1 - y0);
  paintHatchFill(layerCtx, fill, width, height, cs, fillRule);
  ctx.save();
  ctx.clip(fillRule);
  ctx.setTransform(1, 0, 0, 1, 0, 0);
  ctx.globalAlpha *= alpha;
  ctx.drawImage(layer, left, top);
  ctx.restore();
  return true;
}

/** The natural size of the image behind each picture-fill pattern, for the
 *  staggered painter (a pattern does not expose its image). */
const imageFillNaturalSize = new WeakMap<CanvasPattern, { iw: number; ih: number }>();

/** The placement of a picture fill in a `width` × `height` box: the size
 *  of the picture (one tile) and the origin of the tile `align` and
 *  `offset` place. */
function imageFillGeometry(
  fill: ShapeImageFill, iw: number, ih: number, width: number, height: number, cs: number,
): { tileW: number; tileH: number; x: number; y: number } {
  if (fill.layout === 'stretch') return { tileW: width, tileH: height, x: 0, y: 0 };
  const edge = (size: ShapeImageFill['width'], natural: number, box: number): number =>
    size === undefined ? natural * cs : 'pt' in size ? size.pt * PT_TO_PX * cs : size.fraction * box;
  const tileW = edge(fill.width, iw, width);
  const tileH = edge(fill.height, ih, height);
  const tiled = fill.layout === 'tile';
  return {
    tileW, tileH,
    x: (width - tileW) * fill.align[0] + (tiled ? fill.offset[0] * tileW : 0),
    y: (height - tileH) * fill.align[1] + (tiled ? fill.offset[1] * tileH : 0),
  };
}

/**
 * A picture fill (OpenDocument `draw:fill-image`, §16.41): stretched over
 * the shape box, or at its own size (the image's natural size at 96 DPI
 * where an edge is not authored) repeated or drawn once, placed in the box
 * by `align` and, when repeated, moved by `offset`. The image is
 * pre-decoded by the render orchestrator under its package path. A
 * staggered repetition is painted by {@link paintStaggeredImageFill}.
 */
function resolveImageShapeFill(
  ctx: CanvasRenderingContext2D,
  fill: ShapeImageFill,
  width: number,
  height: number,
  cs: number,
  loadedImages?: Map<string, CanvasImageSource | null>,
): CanvasPattern | null {
  const image = loadedImages?.get(fill.imagePath);
  if (!image) return null;
  const natural = image as { width?: number; height?: number };
  const iw = Number(natural.width) || 0;
  const ih = Number(natural.height) || 0;
  if (iw <= 0 || ih <= 0) return null;
  const { tileW, tileH, x, y } = imageFillGeometry(fill, iw, ih, width, height, cs);
  // A picture without a finite, positive size or place paints nothing.
  if (!(tileW > 0 && tileH > 0) || ![tileW, tileH, x, y].every(Number.isFinite)) return null;
  const pattern = ctx.createPattern(image, fill.layout === 'tile' ? 'repeat' : 'no-repeat');
  if (!pattern) return null;
  if (typeof pattern.setTransform === 'function') {
    pattern.setTransform({ a: tileW / iw, b: 0, c: 0, d: tileH / ih, e: x, f: y });
  }
  imageFillNaturalSize.set(pattern, { iw, ih });
  return pattern;
}

/**
 * Paint a repeated picture whose every second row or column of tiles is
 * moved (`shift`, ODF §20.175 `draw:tile-repeat-offset`) into the current
 * path: one band per visible row (or column) of tiles, each filled with the
 * pattern at that band's position. A canvas pattern cannot stagger itself.
 * The bands cover the visible part of the shape only, and tiles under one
 * device pixel are not staggered (the stagger could not be seen), so the
 * work is bounded by the canvas size. Returns false when there is nothing
 * to stagger; the current path is left intact.
 */
function paintStaggeredImageFill(
  ctx: CanvasRenderingContext2D,
  fill: ShapeImageFill,
  pattern: CanvasPattern,
  width: number,
  height: number,
  cs: number,
  fillRule: CanvasFillRule,
): boolean {
  const shift = fill.shift;
  const natural = imageFillNaturalSize.get(pattern);
  if (!shift || fill.layout !== 'tile' || !natural || typeof pattern.setTransform !== 'function') return false;
  const { iw, ih } = natural;
  const { tileW, tileH, x, y } = imageFillGeometry(fill, iw, ih, width, height, cs);
  const { box: [x0, y0, x1, y1], unit } = visibleLocalBox(ctx, width, height);
  if (!(x1 > x0 && y1 > y0)) return true;
  const rows = 'rows' in shift;
  const across = rows ? tileH : tileW;
  if (!(across * unit >= 1) || !Number.isFinite(tileW) || !Number.isFinite(tileH)) return false;
  const start = rows ? y : x;
  const [from, to] = rows ? [y0, y1] : [x0, x1];
  const amount = (rows ? shift.rows * tileW : shift.columns * tileH);
  // The bands over the visible extent, counted: an origin so far away that
  // band numbers lose integer precision has no parity to stagger by, and
  // the count (the visible extent in tiles) bounds the loop by itself.
  const first = Math.floor((from - start) / across);
  const count = Math.ceil((to - start) / across) - first;
  if (!Number.isSafeInteger(first) || !Number.isSafeInteger(count) || !Number.isFinite(amount)) return false;
  ctx.save();
  ctx.clip(fillRule);
  ctx.fillStyle = pattern;
  for (let k = 0; k < count; k++) {
    const band = first + k;
    const moved = band % 2 === 0 ? 0 : amount;
    pattern.setTransform({
      a: tileW / iw, b: 0, c: 0, d: tileH / ih,
      e: x + (rows ? moved : 0), f: y + (rows ? 0 : moved),
    });
    // `fillRect` leaves the current path intact for the stroke after.
    if (rows) ctx.fillRect(x0, start + band * across, x1 - x0, across);
    else ctx.fillRect(start + band * across, y0, across, y1 - y0);
  }
  ctx.restore();
  return true;
}

/** Fill the current path; reuse one raster across a custom shape's subpaths. */
export function fillShape(
  ctx: CanvasRenderingContext2D, shape: ShapeInfo,
  width: number, height: number, cs: number,
  paint = resolveSpreadsheetShapeFill(ctx, shape, width, height, cs),
  fillRule: CanvasFillRule = 'nonzero',
): boolean {
  // The opacity of a hatch or picture fill (colours carry their own alpha).
  const fill = shape.fill;
  const alpha = (fill?.fillType === 'hatch' || fill?.fillType === 'image') && fill.alpha !== undefined
    && Number.isFinite(fill.alpha) ? Math.min(1, Math.max(0, fill.alpha)) : 1;
  if (alpha >= 1) return fillShapeOpaque(ctx, shape, width, height, cs, paint, fillRule);
  if (fill?.fillType === 'hatch' && paintTranslucentHatchFill(ctx, fill, width, height, cs, alpha, fillRule)) return true;
  const previous = ctx.globalAlpha;
  ctx.globalAlpha = previous * alpha;
  try {
    return fillShapeOpaque(ctx, shape, width, height, cs, paint, fillRule);
  } finally {
    ctx.globalAlpha = previous;
  }
}

function fillShapeOpaque(
  ctx: CanvasRenderingContext2D, shape: ShapeInfo,
  width: number, height: number, cs: number,
  paint: ReturnType<typeof resolveSpreadsheetShapeFill>,
  fillRule: CanvasFillRule,
): boolean {
  if (shape.fill?.fillType === 'hatch') return paintHatchFill(ctx, shape.fill, width, height, cs, fillRule);
  if (!paint) return false;
  if (shape.fill?.fillType === 'image' && shape.fill.shift && typeof paint === 'object' && 'setTransform' in paint
      && paintStaggeredImageFill(ctx, shape.fill, paint, width, height, cs, fillRule)) return true;
  ctx.fillStyle = paint;
  ctx.fill(fillRule);
  return true;
}
