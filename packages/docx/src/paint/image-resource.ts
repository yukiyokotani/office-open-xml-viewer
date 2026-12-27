import { drawingMLTileOrigin, isDrawingMLTileBrush, isVmlImageBrush } from './vml-image-brush.js';
import {
  buildCustomPath, buildPresetGeometryFillPath, clipDrawingMLShape, drawImageCropped, paintDrawingMLShape,
  paintOptionalImagePlaceholder, resolveDrawingMLGeometry, withDrawingMLShapeTransform,
} from '@silurus/ooxml-core';
import type { DrawingMLShapePaintPlan, PathCmd } from '@silurus/ooxml-core';
import { hasPresetOwnOutline, outsetOutline } from '@silurus/ooxml-core/internal/outset-outline';
import type { ImagePaintResourceDescriptor, LayoutRect } from '../layout/types.js';
import { isUnavailablePaintResourceHandle, type ResolvedPaintResource } from './resource-session.js';
import type { PaintCanvas2D } from './types.js';

type DrawablePaintResource =
  | ResolvedPaintResource<'image'>
  | ResolvedPaintResource<'picture-bullet'>
  | ResolvedPaintResource<'math'>;

export function drawableHandle(
  resource: DrawablePaintResource,
): CanvasImageSource | undefined {
  if (isUnavailablePaintResourceHandle(resource.handle)) return undefined;
  if (resource.handle === undefined || resource.handle === null) {
    throw new Error(
      `Missing ${resource.descriptor.kind} drawable for ${resource.descriptor.resourceKey}`,
    );
  }
  return resource.handle as CanvasImageSource;
}

/** The outline of a picture lies outside it (WORD_PICTURE_OUTLINE_OUTSIDE).
 * Painted before the picture, a solid line reaches one device pixel under it,
 * so that no background shows between the two antialiased edges. */
function paintPictureOutline(
  descriptor: ImagePaintResourceDescriptor,
  outline: NonNullable<ImagePaintResourceDescriptor['outline']>,
  bounds: LayoutRect,
  ctx: PaintCanvas2D,
): void {
  const matrix = ctx.getTransform?.();
  const seam = !matrix || outline.dashStyle || outline.customDash
    ? 0 : 1 / Math.hypot(matrix.a, matrix.b);
  if (descriptor.geometry) {
    paintSilhouetteOutline(ctx as CanvasRenderingContext2D, picturePlan(descriptor, descriptor.geometry, bounds), outline, seam);
    return;
  }
  const outset = (outline.width - seam) / 2;
  paintDrawingMLShape(ctx as CanvasRenderingContext2D, {
    rect: {
      x: bounds.xPt - outset, y: bounds.yPt - outset,
      w: bounds.widthPt + 2 * outset, h: bounds.heightPt + 2 * outset,
    },
    geometry: { kind: 'preset', name: 'rect', adjustments: [] },
    fill: null,
    stroke: { ...outline, width: outline.width + seam },
    transform: {
      rotationDeg: descriptor.rotation ?? 0, flipH: descriptor.flipH ?? false, flipV: descriptor.flipV ?? false,
    },
  }, 1);
}

function picturePlan(
  descriptor: ImagePaintResourceDescriptor,
  geometry: NonNullable<ImagePaintResourceDescriptor['geometry']>,
  bounds: LayoutRect,
): DrawingMLShapePaintPlan {
  return {
    rect: { x: bounds.xPt, y: bounds.yPt, w: bounds.widthPt, h: bounds.heightPt },
    geometry, fill: null, stroke: null,
    transform: {
      rotationDeg: descriptor.rotation ?? 0, flipH: descriptor.flipH ?? false, flipV: descriptor.flipV ?? false,
    },
  };
}

/** A geometry without a finite path or without area cannot cut the picture,
 * which then keeps its box: the page must not fail to paint over it. */
function withUsableGeometry(descriptor: ImagePaintResourceDescriptor, bounds: LayoutRect): ImagePaintResourceDescriptor {
  if (!descriptor.geometry) return descriptor;
  try {
    if (bounds.widthPt > 0 && bounds.heightPt > 0) {
      resolveDrawingMLGeometry(picturePlan(descriptor, descriptor.geometry, bounds), 1);
      return descriptor;
    }
  } catch (error) {
    if (!(error instanceof RangeError)) throw error;
  }
  return { ...descriptor, geometry: undefined };
}

/** The outline of a picture that its geometry cuts. A solid line is the outer
 * half of a stroke of twice its width, and `seam` inside; a dashed one runs
 * along the parallel line half its width outside, which sets its dashes. */
function paintSilhouetteOutline(
  ctx: CanvasRenderingContext2D,
  picture: DrawingMLShapePaintPlan,
  outline: NonNullable<ImagePaintResourceDescriptor['outline']>,
  seam: number,
): void {
  const { x, y, w, h } = picture.rect;
  const { geometry } = picture;
  const trace = (target: CanvasRenderingContext2D, tx: number, ty: number, tw: number, th: number): void => {
    if (geometry.kind === 'custom') {
      buildCustomPath(target, geometry.subpaths.filter((_, i) => geometry.paint?.[i]?.fill !== 'none'), tx, ty, tw, th);
    } else if (!buildPresetGeometryFillPath(target, geometry.name, tx, ty, tw, th, [...geometry.adjustments])) {
      target.rect(tx, ty, tw, th);
    }
  };
  if (outline.dashStyle || outline.customDash) {
    const parallel = outsetOutline(ctx, trace, { x, y, w, h }, outline.width / 2);
    if (parallel) {
      const line: PathCmd[] = [];
      parallel({
        moveTo: (px: number, py: number) => { line.push({ cmd: 'moveTo', x: (px - x) / w, y: (py - y) / h }); },
        lineTo: (px: number, py: number) => { line.push({ cmd: 'lineTo', x: (px - x) / w, y: (py - y) / h }); },
        closePath: () => { line.push({ cmd: 'close' }); },
      } as CanvasRenderingContext2D, outline.width / 2, outline.lineJoin ?? 'round');
      paintDrawingMLShape(ctx, {
        ...picture, geometry: { kind: 'custom', subpaths: [line] },
        stroke: { ...outline, lineJoin: 'miter', miterLimit: 10 },
      }, 1);
      return;
    }
  }
  withDrawingMLShapeTransform(ctx, picture, () => {
    const upright = { ...picture, transform: { rotationDeg: 0, flipH: false, flipV: false } };
    for (const inside of [false, true]) {
      const width = inside ? seam : outline.width;
      if (!width) continue;
      ctx.save();
      try {
        if (inside) clipDrawingMLShape(ctx, upright);
        else {
          // Twice the width reaches as far as its mitres, up to a limit of 10.
          const pad = width * 11;
          ctx.beginPath();
          ctx.rect(x - pad, y - pad, w + 2 * pad, h + 2 * pad);
          trace(ctx, x, y, w, h);
          ctx.clip('evenodd');
        }
        paintDrawingMLShape(ctx, { ...upright, stroke: { ...outline, width: 2 * width } }, 1);
      } finally { ctx.restore(); }
    }
  });
}

/** Thin canonical image adapter. The shared core primitive owns crop and
 * transform execution. Preserve this helper/re-export for image and
 * picture-bullet callers. */
export function paintImageResource(
  resource: ResolvedPaintResource<'image'> | ResolvedPaintResource<'picture-bullet'>,
  bounds: LayoutRect, ctx: PaintCanvas2D,
  coverageBounds: LayoutRect = bounds,
): void {
  const descriptor = withUsableGeometry(resource.descriptor as ImagePaintResourceDescriptor, bounds);
  if (isDrawingMLTileBrush(resource.handle)) {
    const brush = resource.handle;
    const origin = drawingMLTileOrigin(brush, bounds);
    const sx = brush.tileWidthPt / brush.pixelWidth;
    const sy = brush.tileHeightPt / brush.pixelHeight;
    ctx.save();
    try {
      ctx.globalAlpha *= descriptor.alpha ?? 1;
      const pattern = ctx.createPattern?.(brush.image, 'repeat');
      if (!pattern) throw new Error('Canvas cannot create a retained DrawingML tile pattern');
      ctx.translate(origin.xPt, origin.yPt);
      ctx.scale(sx, sy);
      ctx.fillStyle = pattern;
      ctx.fillRect((coverageBounds.xPt - origin.xPt) / sx, (coverageBounds.yPt - origin.yPt) / sy,
        coverageBounds.widthPt / sx, coverageBounds.heightPt / sy);
    } finally { ctx.restore(); }
    return;
  }
  if (isVmlImageBrush(resource.handle)) {
    const brush = resource.handle;
    const width = brush.width * bounds.widthPt, height = brush.height * bounds.heightPt;
    const x = bounds.xPt + brush.x * bounds.widthPt, y = bounds.yPt + brush.y * bounds.heightPt;
    ctx.save();
    try {
      ctx.globalAlpha *= descriptor.alpha ?? 1;
      if (brush.repeat) {
        const pattern = ctx.createPattern?.(brush.image, 'repeat');
        if (!pattern) throw new Error('Canvas cannot create a retained VML image pattern');
        ctx.translate(x, y);
        ctx.scale(width / brush.pixelWidth, height / brush.pixelHeight);
        ctx.fillStyle = pattern;
        ctx.fillRect((coverageBounds.xPt - x) * brush.pixelWidth / width,
          (coverageBounds.yPt - y) * brush.pixelHeight / height,
          coverageBounds.widthPt * brush.pixelWidth / width, coverageBounds.heightPt * brush.pixelHeight / height);
      } else {
        ctx.drawImage(brush.image, x, y, width, height);
      }
    } finally { ctx.restore(); }
    return;
  }
  const image = drawableHandle(resource);
  const placeholder = isUnavailablePaintResourceHandle(resource.handle) ? resource.handle.placeholder : undefined;
  if (!image && !placeholder) return;
  const options = { transform: { rotation: descriptor.rotation, flipH: descriptor.flipH, flipV: descriptor.flipV, alpha: descriptor.alpha } };
  const { geometry, outline } = descriptor;
  // A preset with outline paths of its own, such as a cube, is stroked on them, over the picture.
  const ownOutline = outline && geometry?.kind === 'preset' && hasPresetOwnOutline(geometry.name);
  if (outline && !ownOutline) paintPictureOutline(descriptor, outline, bounds, ctx);
  if (image) {
    const draw = (projection: typeof options): void => drawImageCropped(ctx as CanvasRenderingContext2D, image,
      descriptor.srcRect, bounds.xPt, bounds.yPt, bounds.widthPt, bounds.heightPt, projection);
    if (descriptor.geometry) {
      // §20.1.9.18: the geometry of a picture cuts it.
      const plan = picturePlan(descriptor, descriptor.geometry, bounds);
      withDrawingMLShapeTransform(ctx as CanvasRenderingContext2D, plan, () => {
        clipDrawingMLShape(ctx as CanvasRenderingContext2D, plan);
        draw({ transform: { alpha: descriptor.alpha } } as typeof options);
      });
    } else draw(options);
    if (ownOutline) {
      paintDrawingMLShape(ctx as CanvasRenderingContext2D, { ...picturePlan(descriptor, geometry, bounds), stroke: outline }, 1);
    }
  } else if (placeholder === 'tiff') {
    paintOptionalImagePlaceholder(ctx as CanvasRenderingContext2D, 'tiff', {
      x: bounds.xPt, y: bounds.yPt, width: bounds.widthPt, height: bounds.heightPt,
    }, options);
  }
}
