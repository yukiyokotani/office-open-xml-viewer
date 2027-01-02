/** Pictures: source, crop, clip, outline and effects. */
import {
  usesPathShade, trackPaintPath, EMU_PER_INCH, EMU_PER_PT as PT_TO_EMU, hasPreset,
  buildPresetGeometryFillPath, getPresetGeometryBounds, getCustomGeometryBounds,
  isScene3dNonIdentity, getCachedSvgImageByPath, getCachedDuotoneBitmapByPath, stretchedSourceFrame,
  preferVectorBlip, drawImageCropped, hasImageEffectOutset, metafileRasterSize,
  isTerminalImageAcquisitionError, isOptionalImageCodecUnavailableError,
  paintOptionalImagePlaceholder, type TiffRenderer, type SvgBlobDecoder,
  type DecodedImageTargetPlan,
} from '@silurus/ooxml-core';
import type { PictureElement } from '../types';
import { emuToPx, hexToRgba } from './context.js';
import {
  rasterTargetOptions, pixelTransform, imagePlanKey, plannedRasterOptions,
} from './image-fill.js';
import { resolveShapeFill, buildCustomPath, applyStroke } from './stroke.js';
import {
  buildPresetOwnOutline, hasPresetOwnOutline, outsetOutline,
} from '@silurus/ooxml-core/internal/outset-outline';
import {
  transformedEffectBounds, type EffectPaint, authoredAlignmentAnchor, projectedEffectGeometry,
  cacheDevicePaint, paintWithRasterEffects,
} from './effects.js';
import {
  type Sp3dLike, type LightRigLike, buildBevelInputs, buildExtrusion, projectScene3dPaint,
  paintBeveledFlat,
} from './scene3d.js';
import { type PreparedPaint, NO_PAINT } from './prepared-paint.js';

function pictureResourcePath(picture: PictureElement): string {
  return !pixelTransform(picture) && preferVectorBlip(picture)
    ? picture.svgImagePath as string
    : picture.imagePath;
}

function paintUnavailablePicture(
  ctx: CanvasRenderingContext2D,
  el: PictureElement,
  scale: number,
  format: 'tiff' | 'pict' = 'tiff',
): void {
  const x = emuToPx(el.x, scale);
  const y = emuToPx(el.y, scale);
  const w = emuToPx(el.width, scale);
  const h = emuToPx(el.height, scale);
  ctx.save();
  try {
    if (el.alpha != null) ctx.globalAlpha *= el.alpha;
    if (el.rotation !== 0 || el.flipH || el.flipV) {
      ctx.translate(x + w / 2, y + h / 2);
      ctx.rotate((el.rotation * Math.PI) / 180);
      ctx.scale(el.flipH ? -1 : 1, el.flipV ? -1 : 1);
      ctx.translate(-(x + w / 2), -(y + h / 2));
    }
    paintOptionalImagePlaceholder(ctx, format, { x, y, width: w, height: h });
  } finally {
    ctx.restore();
  }
}

/** Resolve a picture's drawable source; the returned step paints it without
 *  yielding (see {@link PreparedPaint}). */
export async function preparePicture(
  el: PictureElement,
  scale: number,
  fetchImage?: (path: string, mime: string) => Promise<Blob>,
  tiff?: TiffRenderer,
  dpr = 1,
  svgDecoder?: SvgBlobDecoder,
  imagePlan?: DecodedImageTargetPlan,
): Promise<PreparedPaint> {
  // A PICT picture is an opaque unavailable-image resource, including OOXML
  // parts labeled with this MIME. QuickDraw is unsupported: keep the authored
  // bounds with a visible diagnostic instead of invoking a platform decoder.
  // Each source validates its own container format; this renderer gate
  // validates no PICT bytes and catches no errors from supported image codecs.
  if (el.mimeType === 'image/x-pict') {
    return { paint: (ctx) => paintUnavailablePicture(ctx, el, scale, 'pict') };
  }
  // No byte source → nothing to draw (the lazy pipeline always supplies one in
  // both render modes; this guards the rare misconfiguration).
  if (!fetchImage) return NO_PAINT;
  try {
    // Prefer the vector original (Microsoft svgBlip extension); fall back to the
    // raster on any SVG decode failure. `bitmap` widens to the union of the two
    // drawable sources — both expose numeric .width/.height (used for the
    // srcRect crop below) and both are valid `ctx.drawImage` sources, so every
    // downstream path stays unchanged.
    // `imagePath` is normally a raster (PNG/JPEG), but for a pure-SVG picture
    // with no raster blip it is the SVG part itself — and `createImageBitmap`
    // (getCachedBitmapByPath) cannot rasterize SVG in every browser, so such a
    // picture must also go through the <img>-based SVG decoder (keyed by path).
    const dataIsSvg = el.mimeType === 'image/svg+xml';
    // The picture's intended draw size in points sizes any metafile raster
    // (el.width/height are EMU; /PT_TO_EMU = pt). Unused by the raster/SVG paths.
    // A cropped metafile rasterizes at its FULL picture frame (scaled up by
    // 1/(1−crop)) so the fractional crop below lands correctly; raster blips and
    // uncropped metafiles pass through unchanged. NB: getCachedBitmapByPath is keyed by
    // imagePath plus the required retained resolution. A previously decoded
    // larger variant can satisfy a smaller request; a larger/crop-magnified
    // request receives its own variant, so traversal order cannot reduce quality.
    const rasterSize = metafileRasterSize(
      el.mimeType,
      el.srcRect,
      el.width / PT_TO_EMU,
      el.height / PT_TO_EMU,
    );
    if (!rasterSize) return NO_PAINT;
    const { widthPt, heightPt } = rasterSize;
    const rawTarget = rasterTargetOptions(
      emuToPx(el.width, scale),
      emuToPx(el.height, scale),
      dpr,
      el.srcRect,
    );
    const vector = preferVectorBlip(el) || dataIsSvg;
    const target = vector
      ? rawTarget
      : imagePlan && !pixelTransform(el)
        ? plannedRasterOptions(
          imagePlan,
          imagePlanKey(pictureResourcePath(el), vector ? undefined : pixelTransform(el)),
        )
        : undefined;
    const svgPixelLimit = target && 'maxRetainedPixels' in target
      ? target.maxRetainedPixels as number
      : undefined;
    const svgOptions = {
      ...(target ? {
        targetWidthPx: target.targetWidthPx,
        targetHeightPx: target.targetHeightPx,
        ...(svgPixelLimit === undefined ? {} : { maxRetainedPixels: svgPixelLimit }),
      } : {}),
      workerDecoder: svgDecoder,
    };
    // `null` is reachable when the raster path resolves to an unsupported
    // metafile (a true EMF, or a WMF with no geometry); guarded below.
    let bitmap: ImageBitmap | HTMLImageElement | null;
    // Any pixel transform (ordered chain or a lone duotone) needs a readable
    // raster: the vector original is preferred only for untransformed pictures.
    if (!pixelTransform(el) && preferVectorBlip(el)) {
      // No crop: prefer the vector original (shared gate; see preferVectorBlip).
      // With an a:srcRect crop we skip this branch — the crop math below
      // multiplies fractional srcRect edges by the source's pixel dims, and an
      // SVG HTMLImageElement that declares only a viewBox (no intrinsic
      // width/height) reports the 300×150 default rather than its logical size,
      // so a 9-arg drawImage with a source rect samples the wrong basis. When a
      // real raster exists it has exact pixel dims that make the ECMA-376
      // §20.1.8.55 fractional crop well-defined (handled in the final branch);
      // when only the SVG exists the `dataIsSvg` branch below still draws it
      // (uncropped is the overwhelmingly common case for icons).
      try {
        bitmap = await getCachedSvgImageByPath(el.svgImagePath, fetchImage, svgOptions);
      } catch (error) {
        if (isTerminalImageAcquisitionError(error)) throw error;
        // §20.1.8.23 duotone recolour applies only to the raster fallback — an
        // SVG vector original has no readable pixel grid (matches xlsx).
        bitmap = dataIsSvg
          ? await getCachedSvgImageByPath(el.imagePath, fetchImage, svgOptions)
          : await getCachedDuotoneBitmapByPath(el.imagePath, el.mimeType, pixelTransform(el), fetchImage, {
              widthPt,
              heightPt,
              ...(target ?? {}),
              tiff,
            });
      }
    } else if (dataIsSvg && !pixelTransform(el)) {
      // SVG-only picture (here either because it has a crop, or — defensively —
      // because no svgImagePath was surfaced): decode through the SVG path since
      // createImageBitmap can't. A transformed SVG takes the raster path below.
      bitmap = await getCachedSvgImageByPath(el.imagePath, fetchImage, svgOptions);
    } else {
      // Ordered effects need pixels even for SVG-only sources. The shared
      // decoder rasterizes SVG via the host bridge before applying the chain.
      // §20.1.8.23 duotone recolour on the raster blip (once, at decode time,
      // cached under a colour-suffixed key). No duotone ⇒ this is exactly the
      // former `getCachedBitmapByPath` decode.
      // A chain measured in EMUs (§20.1.8.15) is evaluated on the picture's
      // full source frame: the srcRect window is stretched over the picture.
      const effectFrame = el.blipEffects?.length
        ? stretchedSourceFrame(el.width / PT_TO_EMU, el.height / PT_TO_EMU, el.srcRect, null)
        : null;
      bitmap = await getCachedDuotoneBitmapByPath(
        el.imagePath,
        el.mimeType,
        pixelTransform(el),
        fetchImage,
        { widthPt: effectFrame?.width ?? widthPt, heightPt: effectFrame?.height ?? heightPt,
          ...(target ?? {}), tiff, svgDecoder },
      );
    }
    // Skip a picture whose blip is an unsupported metafile (null bitmap), the
    // same way an SVG-decode failure that also fails its raster fallback would
    // throw out of this try — here we simply return without painting.
    if (!bitmap) return NO_PAINT;
    const source = bitmap;
    return { paint: (ctx) => paintResolvedPicture(ctx, el, source, scale) };
  } catch (error) {
    return pictureFailure(el, scale, error);
  }
}

/** A picture whose source or paint failed: a missing optional TIFF codec
 *  paints the unavailable-picture placeholder, a decoded-image budget or TIFF
 *  decode error propagates, and any other broken image is skipped. */
function pictureFailure(el: PictureElement, scale: number, error: unknown): PreparedPaint {
  // Resource failures (including lazy package extraction) are fatal even when
  // ordinary unsupported/corrupt image content may produce a fallback.
  if (isOptionalImageCodecUnavailableError(error, 'tiff')) {
    return { paint: (ctx) => paintUnavailablePicture(ctx, el, scale) };
  }
  if (isTerminalImageAcquisitionError(error)) {
    return { ...NO_PAINT, failure: { error } };
  }
  return NO_PAINT;
}

function paintResolvedPicture(
  ctx: CanvasRenderingContext2D,
  el: PictureElement,
  bitmap: ImageBitmap | HTMLImageElement,
  scale: number,
): void {
  try {
    ctx.save();
    if (el.alpha != null) ctx.globalAlpha *= el.alpha;
    const x = emuToPx(el.x, scale);
    const y = emuToPx(el.y, scale);
    const w = emuToPx(el.width, scale);
    const h = emuToPx(el.height, scale);
    if (el.rotation !== 0 || el.flipH || el.flipV) {
      ctx.translate(x + w / 2, y + h / 2);
      ctx.rotate((el.rotation * Math.PI) / 180);
      if (el.flipH) ctx.scale(-1, 1);
      if (el.flipV) ctx.scale(1, -1);
      ctx.translate(-(x + w / 2), -(y + h / 2));
    }

    // ── srcRect sub-rectangle (ECMA-376 §20.1.8.55 a:srcRect). Resolve once via
    // the shared core helper so both the live paint and the effect aux paints
    // share identical crop coordinates. Applies to raster blips AND metafiles
    // alike: a cropped metafile was rasterized at its full picture frame above
    // (`metafileRasterSize`), so its bitmap maps to the same fractional source.
    // Trace the picture's clip silhouette (roundRect / custGeom / plain rect).
    // Shared by the clip and the border / contour strokes so the outline always
    // hugs the exact silhouette the bitmap is trimmed to. ECMA-376 §20.1.9.8:
    // a `<p:pic>` may carry `<a:custGeom>` (e.g. a laptop frame) or a roundRect
    // preset clip.
    //
    // `...Subpath` appends the silhouette as a fresh subpath of the CURRENT path
    // (no `beginPath`). Used when combining the silhouette with an enclosing
    // rect for an even-odd "outside" clip region.
    const tracePictureSilhouetteSubpath = (
      target: CanvasRenderingContext2D,
      cx: number,
      cy: number,
      cw: number,
      ch: number,
    ): void => {
      if (el.custGeom && el.custGeom.length > 0) {
        // custGeom takes priority over prstGeom (ECMA-376 §20.1.9.8).
        buildCustomPath(target, el.custGeom, cx, cy, cw, ch);
      } else if (el.prstGeom) {
        // §20.1.9.18 — the picture's preset geometry is its clip silhouette.
        // Driven by the shared preset-geometry engine (roundRect, ellipse, and
        // the other 184 presets), with the avLst adjust handles; the engine
        // substitutes each preset's declared default for any omitted guide.
        const ok = buildPresetGeometryFillPath(
          target,
          el.prstGeom,
          cx,
          cy,
          cw,
          ch,
          el.prstAdjust ?? [],
        );
        // Unknown preset name → fall back to a plain rectangle so the bitmap
        // still draws (matches the pre-generalisation rect fallback).
        if (!ok) target.rect(cx, cy, cw, ch);
      } else {
        target.rect(cx, cy, cw, ch);
      }
    };

    const tracePictureSilhouette = (
      target: CanvasRenderingContext2D,
      cx: number,
      cy: number,
      cw: number,
      ch: number,
    ): void => {
      target.beginPath();
      tracePictureSilhouetteSubpath(target, cx, cy, cw, ch);
    };

    // Apply the picture clip (roundRect / custGeom) at an arbitrary local rect.
    // The rect is parameterised so the same clip applies to the live draw
    // (x,y,w,h) and to the scene3d offscreen (0,0,w,h). A plain rectangle needs
    // no clip (the bitmap already fills the rect), so we only clip when there
    // is an actual non-rectangular / rounded silhouette.
    const applyClipAt = (
      target: CanvasRenderingContext2D,
      cx: number,
      cy: number,
      cw: number,
      ch: number,
    ): void => {
      // §20.1.8.15 grow=true extends the image's coverage; an explicit
      // rectangular preset must not re-clip that authored blur outset.
      const grownRectangle = el.prstGeom === 'rect' && !el.custGeom?.length && hasImageEffectOutset(bitmap);
      if (!grownRectangle && (el.prstGeom || (el.custGeom && el.custGeom.length > 0))) {
        tracePictureSilhouette(target, cx, cy, cw, ch);
        target.clip();
      }
    };

    // Stroke the picture's silhouette with the `<a:ln>` border and/or the
    // `<a:sp3d>` contour edge. Drawn *after* the bitmap inside `paintImageAt`,
    // so when scene3d is active the strokes are warped through the same camera
    // homography and effectLst (reflection / soft edge) re-paints them too —
    // matching PowerPoint, which applies the 3D transform and effects to the
    // framed picture as a whole.
    //
    // The two edges are split because they sit on OPPOSITE sides of the bevel
    // shading: the a:ln border is part of the FRONT FACE (PowerPoint's bevel
    // lip lights the framed picture as one surface — sample-11.pdf p6 shows
    // the lit shelf and dark rim crease ON the beige border), so it is painted
    // before applyBevelShading; the contour approximates the extruded side
    // edge OUTSIDE the front face and must stay out of the lip's distance
    // transform, so it is painted after.
    const ownOutline = el.stroke && !el.custGeom?.length && el.prstGeom && hasPresetOwnOutline(el.prstGeom)
      ? el.prstGeom : null;
    const traceCentredOutline = (
      target: CanvasRenderingContext2D, ox: number, oy: number, ow: number, oh: number,
    ): void => {
      if (!ownOutline) return tracePictureSilhouette(target, ox, oy, ow, oh);
      target.beginPath();
      buildPresetOwnOutline(target, ownOutline, ox, oy, ow, oh, el.prstAdjust ?? []);
    };
    const strokeLnBorder = (
      target: CanvasRenderingContext2D,
      ox: number,
      oy: number,
      ow: number,
      oh: number,
    ): void => {
      // The border (ECMA-376 §20.1.2.2.24) of a picture with a:sp3d, or of a
      // p:sp filled with a picture, is centred on its edge.
      if (el.stroke) {
        if (usesPathShade(el.stroke?.fill)) target = trackPaintPath(target);
        target.save();
        traceCentredOutline(target, ox, oy, ow, oh);
        applyStroke(target, el.stroke, scale, { x: ox, y: oy, w: ow, h: oh }, el.rotation);
        target.stroke();
        target.restore();
      }
    };
    // The border of a picture without a:sp3d lies wholly outside the
    // silhouette, rotated, under a camera or not. The one exception are presets
    // whose filled paths have no stroke (cube, can, bevel): their outline is
    // paths of its own, inner edges included, and centred on them.
    // That of a p:sp filled with a picture is centred; the parser marks it with
    // `ctr`. The outside border is painted before the bitmap and reaches one
    // device pixel under it, so that no background shows between the two
    // antialiased edges.
    const outsideBorder = !el.sp3d && el.stroke?.alignment !== 'ctr' && !ownOutline;
    //
    // A solid border is the outer half of a stroke of twice its width. Dashes
    // and a rectangle follow the parallel line half the width outside, but not
    // under a soft edge: its mask has the doubled stroke, dashes included.
    const isRect = !el.custGeom?.length && (!el.prstGeom || el.prstGeom === 'rect');
    // A stroke of twice the width doubles its caps as well, which would close
    // the gaps of a dotted line. Its dashes take the caps of the authored width
    // into their length and end square.
    const squareDashes = (target: CanvasRenderingContext2D): void => {
      const dash = target.getLineDash();
      if (target.lineCap === 'butt' || !dash.length) return;
      const cap = target.lineWidth;
      target.lineCap = 'butt';
      target.setLineDash(dash.map((length, i) => (i % 2 ? Math.max(0, length - cap) : length + cap)));
      target.lineDashOffset = cap / 2;
    };
    const strokeOutsideBorder = (
      target: CanvasRenderingContext2D,
      ox: number,
      oy: number,
      ow: number,
      oh: number,
    ): void => {
      if (!el.stroke) return;
      if (usesPathShade(el.stroke.fill)) target = trackPaintPath(target);
      const half = (el.stroke.width * scale) / 2;
      const seam = 1 / ctxDevScale;
      const box = { x: ox, y: oy, w: ow, h: oh };
      // The parallel line is closed; an open side has no outline.
      const open = el.custGeom?.some((path) => path.some(({ cmd }, i) =>
        cmd !== 'close' && cmd !== 'moveTo' && (path[i + 1]?.cmd ?? 'moveTo') === 'moveTo'));
      const outset = !el.softEdge && !open
        && (isRect || (el.stroke.dashStyle ?? 'solid') !== 'solid' || el.stroke.customDash?.length)
        ? outsetOutline(target, tracePictureSilhouetteSubpath, box, half) : null;
      const trace = (distance: number): void => {
        if (!outset) return tracePictureSilhouette(target, ox, oy, ow, oh);
        target.beginPath();
        // The line of a rectangle has sharp corners and its stroke the join.
        outset(target, distance, isRect ? 'miter' : el.stroke?.lineJoin ?? target.lineJoin);
      };
      target.save();
      if (el.stroke.fill) trace(half);
      applyStroke(target, el.stroke, scale,
        { x: ox - half, y: oy - half, w: ow + 2 * half, h: oh + 2 * half }, el.rotation);
      const width = target.lineWidth;
      if (outset) {
        // A line thinner than the seam runs along the silhouette itself.
        const at = Math.max(0, (width - seam) / 2);
        trace(at);
        if (!isRect) {
          target.lineJoin = 'miter';
          target.miterLimit = 10;
        }
        target.lineWidth = 2 * (width - at);
        target.stroke();
      } else {
        squareDashes(target);
        // The outer half, then the seam. Two clips that meet on the silhouette
        // leave its pixels partly bare, so the seam of an opaque line runs over
        // both sides; that of a translucent one would show there.
        const { fill, color } = el.stroke;
        const colors = fill?.fillType === 'gradient' ? fill.stops.map((stop) => stop.color)
          : !fill ? [color] : fill.fillType === 'solid' ? [fill.color] : [];
        const opaque = colors.length > 0 && colors.every((value) => /^#?[\da-f]{6}(ff)?$/i.test(value));
        for (const inside of [false, true]) {
          target.save();
          if (!inside || !opaque) {
            target.beginPath();
            // Twice the width reaches as far as its mitres, up to the limit of 10.
            const pad = width * 11;
            if (!inside) target.rect(ox - ow - pad, oy - oh - pad, 3 * ow + 2 * pad, 3 * oh + 2 * pad);
            tracePictureSilhouetteSubpath(target, ox, oy, ow, oh);
            target.clip('evenodd');
          }
          tracePictureSilhouette(target, ox, oy, ow, oh);
          target.lineWidth = 2 * (inside ? Math.min(seam, width) : width);
          target.stroke();
          target.restore();
        }
      }
      target.restore();
    };
    const strokeContourEdge = (
      target: CanvasRenderingContext2D,
      ox: number,
      oy: number,
      ow: number,
      oh: number,
    ): void => {
      // sp3d contour edge (ECMA-376 §20.1.5.12 `contourW` / `<a:contourClr>`).
      //    The spec's contour is the extruded 3D edge surface lit by the scene's
      //    light rig. We draw a FLAT approximation: a uniform-width outline in
      //    the contour colour, with no per-edge light-rig response. (The bevel
      //    lip itself IS shaded — applyBevelShading runs on the body before this;
      //    the contour is the thin rim OUTSIDE that bevel.) Position assumption:
      //    the contour grows OUTWARD from the front face in 3D, so we draw it as
      //    an OUTSIDE-aligned stroke (the framed edge sits just beyond the
      //    picture, not over the image). Canvas has no outside-stroke mode, so we
      //    (a) clip to the region OUTSIDE the silhouette — traced silhouette + an
      //    enclosing rect with the even-odd rule — then (b) stroke the silhouette
      //    at 2× width centred on the edge; only the outer half survives the clip.
      const sp3d = el.sp3d;
      if (sp3d && (sp3d.contourW ?? 0) > 0 && sp3d.contourClr) {
        const wPx = Math.max(0.5, (sp3d.contourW as number) * scale);
        target.save();
        // Clip to everything OUTSIDE the silhouette: trace the silhouette plus a
        // generously enlarged enclosing rect, filled even-odd, so the silhouette
        // interior is excluded from the clip region.
        target.beginPath();
        const pad = wPx * 2 + Math.max(ow, oh);
        target.rect(ox - pad, oy - pad, ow + 2 * pad, oh + 2 * pad);
        tracePictureSilhouetteSubpath(target, ox, oy, ow, oh);
        target.clip('evenodd');
        target.beginPath();
        tracePictureSilhouette(target, ox, oy, ow, oh);
        target.strokeStyle = hexToRgba(sp3d.contourClr);
        target.lineWidth = wPx * 2;
        target.setLineDash([]);
        target.stroke();
        target.restore();
      }
    };

    // scene3d (ECMA-376 §20.1.5.5 camera projection). Active only when the
    // camera actually transforms the shape; identity/front cameras fall through
    // to the normal flat draw (but sp3d bevel/extrusion still apply via the flat
    // path below). sp3d bevel/extrusion shading is wired in just after this; the
    // contour edge is the flat approximation in strokeContourEdge.
    const pictureCamera = el.scene3d && { ...el.scene3d.camera, unitsPerInch: EMU_PER_INCH * scale,
      sceneDepth: (el.sp3d?.extrusionH ?? 0) * scale };
    const scene3d = pictureCamera && isScene3dNonIdentity(
      pictureCamera, w, h, (el.sp3d?.extrusionH ?? 0) * scale,
    ) ? { ...el.scene3d, camera: pictureCamera } : null;

    // Paint JUST the (clipped, optionally cropped) bitmap body at a local rect —
    // no border/contour. Separated from the edges so the bevel shading reads the
    // body silhouette's alpha without the outside-aligned contour stroke.
    const paintBitmapBodyAt = (
      target: CanvasRenderingContext2D,
      ox: number,
      oy: number,
      ow: number,
      oh: number,
    ): void => {
      // spPr fill (§19.3.1.37): painted inside the silhouette BEHIND the blip,
      // visible through transparent pixels. Image fills need their own decode
      // and are not painted here.
      const backing = el.fill && el.fill.fillType !== 'none' && el.fill.fillType !== 'image'
        ? resolveShapeFill(el.fill, target, ox, oy, ow, oh, el.rotation, scale * PT_TO_EMU, tracePictureSilhouetteSubpath)
        : null;
      if (backing) {
        target.save();
        tracePictureSilhouette(target, ox, oy, ow, oh);
        target.fillStyle = backing;
        target.fill();
        target.restore();
      }
      target.save();
      applyClipAt(target, ox, oy, ow, oh);
      if (el.fillMargin) {
        const { l, t, r, b } = el.fillMargin;
        target.beginPath();
        target.rect(ox + ow * l, oy + oh * t, ow * (1 - l - r), oh * (1 - t - b));
        target.clip();
      }
      drawImageCropped(target, bitmap, el.srcRect, ox, oy, ow, oh);
      target.restore();
    };

    // Paint the full picture body (bitmap + edges) at a local rect. Used by the
    // effect aux re-paints (reflection / soft edge) and the headless flat path,
    // which don't apply bevel.
    const paintImageAt = (
      target: CanvasRenderingContext2D,
      ox: number,
      oy: number,
      ow: number,
      oh: number,
    ): void => {
      paintFaceAt(target, ox, oy, ow, oh);
      strokeContourEdge(target, ox, oy, ow, oh);
    };

    // Front face for the bevel paths: the clipped bitmap PLUS its a:ln border.
    // The bevel's distance transform then starts at the border's outer edge and
    // its lit/shadowed lip shades the border itself, matching PowerPoint (and
    // the p:sp path, whose recursive body render also includes the stroke).
    const paintFaceAt = (
      target: CanvasRenderingContext2D,
      ox: number,
      oy: number,
      ow: number,
      oh: number,
    ): void => {
      if (outsideBorder) strokeOutsideBorder(target, ox, oy, ow, oh);
      paintBitmapBodyAt(target, ox, oy, ow, oh);
      if (!outsideBorder) strokeLnBorder(target, ox, oy, ow, oh);
    };

    // ── sp3d bevel (ECMA-376 §20.1.5.12 bevelT/bevelB, Phase B). Device-px lip
    //    shading baked into the body bitmap before any camera projection so the
    //    rim rides the warp. The light comes from the scene's lightRig; with no
    //    rig PowerPoint's default 3-D scene light (threePt / "t") applies.
    const tf0 = ctx.getTransform();
    const det0 = Math.abs(tf0.a * tf0.d - tf0.b * tf0.c);
    const ctxDevScale = det0 > 0 ? Math.sqrt(det0) : 1;
    const bevels = buildBevelInputs(
      el.sp3d as Sp3dLike | undefined,
      el.scene3d?.lightRig as LightRigLike | undefined,
      (el.sp3d as Sp3dLike | undefined) ? (el.sp3d as { prstMaterial?: string }).prstMaterial : undefined,
      scale,
      ctxDevScale,
      el.scene3d?.camera,
    );
    const backDepthCss = (bevels.find(bevel => bevel.bottom)?.depthPx ?? 0) / ctxDevScale;
    // Extrusion side wall only resolves under a camera that turns it visible
    // (§20.1.5.12). Computed against the active camera so a face-on view yields
    // null (no wall) and a tilted view reveals it.
    const extrusion = scene3d
      ? buildExtrusion(el.sp3d as Sp3dLike | undefined, scene3d.camera, w, h, scale, ctxDevScale)
      : null;

    // Offscreen edge margin (CSS px) for the bevel/scene3d paths: everything a
    // picture legitimately paints OUTSIDE its w×h box. The part of the border
    // outside it, the outside-aligned contour, the extrusion's screen sweep, plus
    // 2 px so the silhouette's antialiasing never touches the offscreen border
    // (the bevel EDT treats that border as background). See edgePadCss docs.
    const borderCss = el.stroke ? (el.stroke.width * scale) / (outsideBorder ? 1 : 2) : 0;
    const contourCss = el.sp3d?.contourW ? el.sp3d.contourW * scale : 0;
    const extrusionCss = extrusion
      ? Math.hypot(extrusion.offsetX, extrusion.offsetY) / ctxDevScale
      : 0;
    const edgePadCss = borderCss + contourCss + extrusionCss + 2;

    // Draw the (clipped, optionally cropped) bitmap into a target context. This
    // is the picture "body" that the effect helpers re-paint onto aux canvases,
    // so reflections/soft edges mirror the real image rather than a flat shape.
    // When scene3d is active the body is warped through the camera homography
    // first; effects then composite over the projected result (PowerPoint
    // applies effects after the 3D transform). When sp3d carries a bevel the lip
    // shading is baked into the body before the warp (or blit, for an identity
    // camera) so it tracks the silhouette and the projection.
    const paintImage = (target: CanvasRenderingContext2D): void => {
      if (scene3d) {
        const ok = projectScene3dPaint(target, scene3d.camera, x, y, w, h, paintFaceAt, {
          bevels,
          backDepthCss,
          extrusion: extrusion ?? undefined,
          paintEdges: strokeContourEdge,
          edgePadCss,
        });
        if (ok) return;
        // Headless fallback: draw flat (no bevel).
      } else if (bevels.length > 0) {
        const ok = paintBeveledFlat(
          target,
          x,
          y,
          w,
          h,
          bevels,
          paintFaceAt,
          strokeContourEdge,
          edgePadCss,
        );
        if (ok) return;
      }
      paintImageAt(target, x, y, w, h);
    };

    // Flat unbeveled pictures retain their opaque clip mask. Rasterized 3-D
    // bodies supply full mesh geometry to the dedicated coverage pass below.
    // A soft edge fades the picture and the border beyond its silhouette as one.
    const paintMaskAt = (
      target: CanvasRenderingContext2D,
      color: string,
      ox: number,
      oy: number,
      ow: number,
      oh: number,
    ): void => {
      target.save();
      target.fillStyle = color;
      if (el.softEdge && el.stroke && (outsideBorder || ownOutline)) {
        // Not clipped to the outside: a seam to the fill, however thin, would
        // be an edge of its own and fade.
        applyStroke(target, { ...el.stroke, fill: undefined }, scale);
        if (outsideBorder) {
          squareDashes(target);
          target.lineWidth *= 2;
        }
        target.strokeStyle = color;
        traceCentredOutline(target, ox, oy, ow, oh);
        target.stroke();
      }
      applyClipAt(target, ox, oy, ow, oh);
      target.fillRect(ox, oy, ow, oh);
      target.restore();
    };

    // ── effectLst (§19.3.1.37 routes p:pic's spPr through CT_ShapeProperties,
    // so §20.1.8.16 effects apply to images). Same sequence as the p:sp path.
    const liveTransform = ctx.getTransform();
    const det = Math.abs(
      liveTransform.a * liveTransform.d - liveTransform.b * liveTransform.c,
    );
    const devScale = det > 0 ? Math.sqrt(det) : 1;
    const paintedPad = borderCss + contourCss;
    const clipGeometryBounds = el.custGeom && el.custGeom.length > 0
      ? getCustomGeometryBounds(el.custGeom, x, y, w, h)
      : el.prstGeom && hasPreset(el.prstGeom.toLowerCase())
        ? getPresetGeometryBounds(
            el.prstGeom.toLowerCase(),
            x,
            y,
            w,
            h,
            el.prstAdjust ?? [],
          )
        : null;
    const flatGeometryBounds = clipGeometryBounds ?? { x, y, w, h };
    const projectedGeometry = scene3d
      ? projectedEffectGeometry(
          scene3d.camera,
          liveTransform,
          x,
          y,
          w,
          h,
          edgePadCss,
          el.shadow?.algn,
          backDepthCss,
        )
      : {
          bbox: transformedEffectBounds(
            liveTransform,
            flatGeometryBounds.x - paintedPad,
            flatGeometryBounds.y - paintedPad,
            flatGeometryBounds.w + paintedPad * 2,
            flatGeometryBounds.h + paintedPad * 2,
          ),
          anchor: authoredAlignmentAnchor(
            liveTransform,
            x,
            y,
            w,
            h,
            el.shadow?.algn,
          ),
        };
    const effScale = scale * devScale; // EMU → device px
    const hasRasterEffects = Boolean(
      el.shadow || el.innerShadow || el.glow || el.softEdge || el.reflection,
    );
    const rawMask: EffectPaint = (target) => paintMaskAt(target, '#000', x, y, w, h);
    const effectBody = scene3d && hasRasterEffects
      ? cacheDevicePaint(paintImage, liveTransform, projectedGeometry.bbox, {
          w: (ctx.canvas as { width: number }).width || 0,
          h: (ctx.canvas as { height: number }).height || 0,
        })
      : paintImage;
    // ECMA-376 §20.1.5.12 includes bevels, extrusion and contour in the 3-D
    // shape. The shared effects dispatcher derives a dedicated opaque coverage
    // mask from the complete projected raster, preserving walls and mesh holes.
    // Its source color/opacity remain exclusively in the body; innerShdw owns
    // its own color, and softEdge must preserve interior fill opacity (§20.1.8).
    // Bounds/padding already come from the body's shared projectedSurface.
    const rasterMask = Boolean(scene3d) || bevels.length > 0;
    const effectMask = rasterMask ? effectBody : rawMask;
    // The caller paints this prepared picture in the slide pattern scope,
    // including transparent blip areas and any authored rotation or flip.
    paintWithRasterEffects(
      ctx,
      el,
      effectBody,
      effectMask,
      projectedGeometry.bbox,
      projectedGeometry.anchor,
      scale,
      effScale,
      liveTransform,
      true,
      rasterMask,
    );

    ctx.restore();
    // bitmap is owned by getCachedBitmapByPath's cache — do not close it here.
  } catch (error) {
    const failure = pictureFailure(el, scale, error);
    failure.paint(ctx);
    if (failure.failure) throw failure.failure.error;
  }
}
