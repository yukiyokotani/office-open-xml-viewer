/** Worksheet shapes: placement, geometry, stroke and stroke hit test. */
import {
  type CjkLang, measurePaintBounds, type Stroke, blipEffectsMayExtendCoverage, usesPathShade,
  trackPaintPath, currentStrokeBounds, paintOptionalImagePlaceholder, pathFillModeOverlay,
  renderPresetShape, PT_TO_PX, EMU_PER_PX, drawImageCropped, applyStroke, resolveFill,
  getConnectorAnchors, lineEndPaintExtent, lineEndRetract, traceTrimmedPath, planPresetLeader,
  tracePlannedPresetLeader, getPresetTextRect, drawPresetLineEndArrows, EMU_PER_PT,
  type LineEndAnchors,
} from '@silurus/ooxml-core';
import { drawingMlTextRect } from '@silurus/ooxml-core/internal/drawingml-text';
import type { Worksheet, ShapeInfo, ShapeAnchor } from '../types.js';
import type { SheetAxis } from '../internal/grid-axis-geometry.js';
import { resolveWorksheetAnchorRect } from '../internal/initial-anchor-sizes.js';
import type { DrawingPane } from '../internal/drawing-panes.js';
import { isOptionalImageUnavailable } from '../internal/optional-image-fallback.js';
import { rotatedImageBounds, type ImageTransformRect } from '../internal/image-anchor-transform.js';
import { sheetAnchoredRectX, sheetXForCol, sheetYForRow } from './sheet-position.js';
import { imageCacheKey, groupLeafEffectFrame, imagePixelTransform } from './picture.js';
import { appendSpreadsheetCustomPath, decoratedEnd, customLineEndAnchors } from './shape-path.js';
import {
  axisAlignedPatternTransform, resolveSpreadsheetShapeFill, fillShape,
} from './shape-fill.js';
import { shapeTextIsFitted, shapeTextCutsLines, drawShapeText } from './shape-text.js';

/** Extent of a shape's outline and stroke, from the top left of its box. */
const shapeInk = new WeakMap<ShapeInfo, { width: number; height: number; cs: number; ink: ImageTransformRect | null }>();

/** The tail of a callout, a bent connector, a line end or a custom path can
 * leave the box by any distance, so run the painter and take its bounds. They
 * are kept for the size and zoom, as every frame asks for them. Only the
 * outline counts, so a plain fill stands in for the shape's own, which may be
 * a picture that is not loaded. Text is left out: measuring it lays it out once
 * more. So text that overflows its shape is cut at a freeze line that the shape
 * itself does not reach. */
function shapeInkBounds(
  ctx: CanvasRenderingContext2D, shape: ShapeInfo, width: number, height: number, cs: number,
): ImageTransformRect | null {
  const kept = shapeInk.get(shape);
  if (kept && kept.width === width && kept.height === height && kept.cs === cs) return kept.ink;
  const bounds = measurePaintBounds(ctx, (target) =>
    drawShape(target, { ...shape, text: undefined, fill: undefined, fillColor: '#000000', strokeFill: undefined }, 0, 0, width, height, cs));
  const ink = bounds ? { x: bounds.x, y: bounds.y, width: bounds.w, height: bounds.h } : null;
  shapeInk.set(shape, { width, height, cs, ink });
  return ink;
}

/** Paint one leaf of a shape anchor in the panes that show part of it. */
export function renderShape(
  ctx: CanvasRenderingContext2D,
  ws: Worksheet,
  colAxis: SheetAxis,
  rowAxis: SheetAxis,
  cs: number,
  panes: readonly DrawingPane[],
  loadedImages: Map<string, CanvasImageSource | null> | undefined,
  rtl: boolean,
  canvasW: number,
  // The worksheet's own object: retained initial sizes are keyed by identity.
  anchor: ShapeAnchor,
  shape: ShapeInfo,
  cjkFallback?: CjkLang,
  printed = false,
): void {
  // Same resolver as renderImages. Normalized child transforms below are
  // raw and only scale into this rectangle.
  const { x: x1, y: y1, width: w, height: h } = resolveWorksheetAnchorRect(
    ws, anchor, colAxis, rowAxis, cs,
  );
  // A box without area along one edge is a horizontal or vertical line
  // (its stroke is all there is to draw); one without any extent, or with
  // a negative one, is nothing.
  if (!(w >= 0 && h >= 0 && (w > 0 || h > 0))) return;
  const sw = shape.w * w;
  const sh = shape.h * h;
  if (!(sw >= 0 && sh >= 0 && (sw > 0 || sh > 0))) return;
  // Only a stroked line (preset or custom geometry) is drawn without area.
  if ((sw === 0 || sh === 0)
    && !((shape.geom?.type === 'preset' || shape.geom?.type === 'custom') && shape.strokeColor && shape.strokeWidth > 0)) return;

  const placed = panes.map((pane) => {
    const logicalX = pane.scrollAreaX + (x1 - sheetXForCol(colAxis, pane.startCol)) - pane.scrollOffsetX;
    const x = sheetAnchoredRectX(logicalX, w, canvasW, rtl);
    const y = pane.scrollAreaY + (y1 - sheetYForRow(rowAxis, pane.startRow)) - pane.scrollOffsetY;
    const clipX = sheetAnchoredRectX(pane.scrollAreaX, pane.scrollAreaW, canvasW, rtl);
    const meets = (rect: ImageTransformRect): boolean =>
      rect.x + rect.width >= clipX && rect.x <= clipX + pane.scrollAreaW
      && rect.y + rect.height >= pane.scrollAreaY && rect.y <= pane.scrollAreaY + pane.scrollAreaH;
    const leaf = { x: x + shape.x * w, y: y + shape.y * h };
    // The leaf alone is turned, and by any angle: part of it can be in view
    // while the group rectangle is not.
    const near = meets({ x, y, width: w, height: h })
      || meets(rotatedImageBounds({ ...leaf, width: sw, height: sh }, shape.rot));
    return { pane, clipX, ...leaf, meets, near };
  });
  // A picture leaf with a CT_Blip chain may paint an effect outset beyond
  // these rectangles; such leaves are not culled by them.
  const effectLeaf = shape.geom?.type === 'image' && blipEffectsMayExtendCoverage(shape.geom.blipEffects ?? []);
  // On paper the part outside the box may stand on a page of its own.
  if (!effectLeaf && !printed && !placed.some(({ near }) => near)) return;
  const ink = (printed || panes.length > 1) && shape.geom?.type !== 'image' ? shapeInkBounds(ctx, shape, sw, sh, cs) : null;
  for (const { pane, clipX, x, y, meets, near } of placed) {
    if (!effectLeaf && !near
      && !(ink && meets({ ...ink, x: x + ink.x, y: y + ink.y }))) continue;
    ctx.save();
    ctx.beginPath();
    ctx.rect(clipX, pane.scrollAreaY, pane.scrollAreaW, pane.scrollAreaH);
    ctx.clip();
    drawShape(ctx, shape, x, y, sw, sh, cs, loadedImages, cjkFallback, anchor);
    ctx.restore();
  }
}

/** Takes the paths of a shape in place of the painter: each one that the
 * painter would fill or stroke, and the decorated ends of a line. */
interface ShapeHitProbe {
  fill(rule: CanvasFillRule): void;
  stroke(lineEnds?: LineEndAnchors): void;
}

function drawShape(
  ctx: CanvasRenderingContext2D,
  shape: ShapeInfo,
  sx: number, sy: number, sw: number, sh: number,
  cs: number,
  loadedImages?: Map<string, CanvasImageSource | null>,
  cjkFallback?: CjkLang,
  group?: { readonly nativeExtCx: number; readonly nativeExtCy: number },
  probe?: ShapeHitProbe,
): void {
  if (!probe && usesPathShade(shape.strokeFill)) ctx = trackPaintPath(ctx);
  // Line width and line-end sizes use the same zoomed scale as the geometry
  // (see shapeStrokeScale), so the body stroke and its decorations agree.
  const strokeScale = shapeStrokeScale(cs);
  const strokePath = () => probe ? probe.stroke() : strokeShapePath(ctx, shape, sw, sh, cs);
  ctx.save();
  if (!probe && (shape.rot !== 0 || shape.flipH || shape.flipV)) {
    ctx.translate(sx + sw / 2, sy + sh / 2);
    ctx.rotate((shape.rot * Math.PI) / 180);
    ctx.scale(shape.flipH ? -1 : 1, shape.flipV ? -1 : 1);
    ctx.translate(-sw / 2, -sh / 2);
  } else if (!probe) {
    ctx.translate(sx, sy);
  }

  if (shape.geom.type === 'custom') {
    const fill = probe ? null : resolveSpreadsheetShapeFill(ctx, shape, sw, sh, cs, loadedImages);
    const paths = shape.geom.paths.filter(path => path.w > 0 && path.h > 0);
    // ECMA-376 §20.1.8.38 / §20.1.8.57: a custom-geometry line (an
    // `xdr:cxnSp` / `xdr:sp` with `a:custGeom`, or an OpenDocument connector
    // path) takes its head on the first path's open start and its tail on
    // the last path's open end; those paths stop where the decoration
    // starts, as for the preset leaders.
    const stroke = shapeStroke(shape);
    const lineEnds = stroke && (decoratedEnd(stroke.headEnd) || decoratedEnd(stroke.tailEnd))
      ? customLineEndAnchors(paths, sw, sh) : null;
    const headTrim = lineEnds?.start && stroke?.headEnd ? lineEndRetract(stroke.headEnd, stroke, strokeScale, EMU_PER_PT) : 0;
    const tailTrim = lineEnds?.end && stroke?.tailEnd ? lineEndRetract(stroke.tailEnd, stroke, strokeScale, EMU_PER_PT) : 0;
    paths.forEach((path, index) => {
      ctx.beginPath();
      appendSpreadsheetCustomPath(ctx, path, 0, 0, sw, sh);
      // ECMA-376 §20.1.9.15: each custom path carries its own fill mode and
      // stroke flag. `fill="none"` leaves the path unfilled and `stroke="0"`
      // unstroked. The lighten/darken modes shade the fill by the amounts
      // measured from PowerPoint's output (shared with the preset engine).
      const fillRule = (path as { __evenOdd?: boolean }).__evenOdd ? 'evenodd' : 'nonzero';
      if (probe) {
        if (path.fill !== 'none') probe.fill(fillRule);
      } else if (path.fill !== 'none' && fillShape(ctx, shape, sw, sh, cs, fill, fillRule)) {
        const overlay = pathFillModeOverlay(path.fill);
        if (overlay) {
          ctx.fillStyle = overlay;
          ctx.fill(fillRule);
        }
      }
      if (path.stroke === false) return;
      const head = index === 0 ? headTrim : 0;
      const tail = index === paths.length - 1 ? tailTrim : 0;
      if (head > 0 || tail > 0) {
        ctx.beginPath();
        traceTrimmedPath(ctx, sink => appendSpreadsheetCustomPath(sink, path, 0, 0, sw, sh), head, tail);
      }
      strokePath();
    });
    if (lineEnds && stroke) {
      if (probe) probe.stroke(lineEnds);
      else drawPresetLineEndArrows(ctx, lineEnds, stroke, strokeScale, EMU_PER_PT,
        { x: 0, y: 0, w: sw, h: sh }, shape.rot, PT_TO_PX * cs,
        { hostFrame: true, patternCoordinateTransform: axisAlignedPatternTransform(shape, sw, sh) });
    }
  } else if (shape.geom.type === 'preset') {
    // Drive the shape off the ECMA-376 §20.1.9 spec-driven preset engine
    // (presets.json from presetShapeDefinitions.xml). It honours each path's
    // own fill/stroke attributes, so a parallelogram / rtTriangle / callout
    // renders with its true outline instead of the old rect fallback. The
    // engine returns false for presets it doesn't carry; only then do we fall
    // back to a plain rectangle.
    const baseFill = probe ? null : resolveSpreadsheetShapeFill(ctx, shape, sw, sh, cs, loadedImages);
    const applyAndStroke = shape.strokeColor && shape.strokeWidth > 0
      ? strokePath
      : null;
    // ECMA-376 §20.1.8.38 / §20.1.8.57 `a:headEnd` / `a:tailEnd` on a
    // connector or callout leader (an `xdr:cxnSp`, a line `xdr:sp`, or an
    // OpenDocument line/connector): the shared core policy decides whether the
    // leader is re-stroked trimmed at the decorated ends, in which case the
    // preset engine must not stroke the full-length leader underneath.
    const stroke = shapeStroke(shape);
    const geomName = shape.geom.name.toLowerCase();
    const leader = planPresetLeader(geomName, stroke, strokeScale, EMU_PER_PT);
    const lineEnds = leader?.decorated ? leader : null;
    const skipTrailingStroke = lineEnds?.restroke != null;
    // Hatches, staggered picture tiles and translucent pictures are painted,
    // not set as a fill style: the preset engine hands its path to the same
    // painter.
    const paintFill = probe ? () => { probe.fill('nonzero'); return false; } : (shape.fill?.fillType === 'hatch'
      || (shape.fill?.fillType === 'image' && (shape.fill.shift || shape.fill.alpha !== undefined)))
      ? (target: CanvasRenderingContext2D) => fillShape(target, shape, sw, sh, cs, baseFill)
      : undefined;
    const adj = shape.geom.adj ?? [];
    const drawn = renderPresetShape(
      ctx,
      shape.geom.name,
      0,
      0,
      sw,
      sh,
      adj,
      baseFill,
      applyAndStroke,
      // xlsx shapes carry no drop shadow on the body, so there's nothing to
      // clear between the engine's fill and stroke passes.
      () => {},
      skipTrailingStroke || paintFill
        ? { ...(skipTrailingStroke ? { skipTrailingStroke: true } : {}), ...(paintFill ? { paintFill } : {}) }
        : undefined,
    );
    if (drawn && lineEnds && stroke) {
      const anchors = getConnectorAnchors(geomName, 0, 0, sw, sh, adj);
      if (anchors) {
        // The trimmed leader goes through the body's stroke host, so a
        // gradient / pattern `a:ln` resolves against the leader's own coverage.
        ctx.beginPath();
        if (tracePlannedPresetLeader(ctx, lineEnds, geomName, anchors, 0, 0, sw, sh, adj)) {
          strokePath();
        }
        // Gradient / pattern decorations continue the leader's brush: the
        // same shade frame, pattern transform and host CTM as strokeShapePath.
        if (probe) probe.stroke(anchors);
        else drawPresetLineEndArrows(ctx, anchors, stroke, strokeScale, EMU_PER_PT,
          { x: 0, y: 0, w: sw, h: sh }, shape.rot, PT_TO_PX * cs,
          { hostFrame: true, patternCoordinateTransform: axisAlignedPatternTransform(shape, sw, sh) });
      }
    }
    if (!drawn) {
      ctx.beginPath();
      ctx.rect(0, 0, sw, sh);
      if (probe) probe.fill('nonzero');
      else fillShape(ctx, shape, sw, sh, cs, baseFill);
      strokePath();
    }
  } else if (!probe && shape.geom.type === 'image') {
    // Image leaf inside a group (e.g. a sun-emoji clip-art nested in the
    // calendar header). The caller pre-decodes every image path seen in
    // `ws.shapeGroups[*].shapes[*].geom` via XlsxWorkbook.renderViewport,
    // so we should normally have it in `loadedImages` (keyed by imagePath).
    // Missing ordinary sources remain a silent skip. A recognized TIFF that the
    // optional codec cannot provide carries an explicit frame-local placeholder
    // mark.
    const imageGeom = shape.geom;
    const effectFrame = group ? groupLeafEffectFrame(group, shape) : undefined;
    const lookupKey = imageCacheKey(imageGeom.imagePath, imagePixelTransform(imageGeom, effectFrame), effectFrame);
    const img = loadedImages?.get(lookupKey);
    const tiffUnavailable = isOptionalImageUnavailable(loadedImages, lookupKey, 'tiff');
    if (img || tiffUnavailable) {
      // Honor an `<a:srcRect>` crop on the leaf pic (oneCellAnchor / grpSp leaf),
      // same as the top-level anchor path (ECMA-376 §20.1.8.55). Apply the leaf's
      // `<a:alphaModFix>` opacity (§20.1.8.6) via globalAlpha, saved/restored.
      const leafAlpha = imageGeom.alpha;
      const paint = () => {
        if (img) {
          drawImageCropped(ctx, img, imageGeom.srcRect, 0, 0, sw, sh);
        } else {
          paintOptionalImagePlaceholder(ctx, 'tiff', { x: 0, y: 0, width: sw, height: sh });
        }
      };
      if (leafAlpha != null && leafAlpha < 1) {
        ctx.save();
        ctx.globalAlpha = leafAlpha;
        paint();
        ctx.restore();
      } else {
        paint();
      }
    }
  }
  // Shape text body (ECMA-376 §20.5.2.34 `<xdr:txBody>`). Drawn after
  // fill/stroke so it sits on top of the shape's background.
  // Insets that leave no room set the text at their midpoint
  // (drawingMlTextRect), as Excel does. A source that does not state the
  // overflow shows none there, as it would cover the cells around the box.
  const text = shape.text;
  const room = text && !text.vertOverflow ? drawingMlTextRect(sw, sh, text, cs / EMU_PER_PX) : null;
  if (!probe && text && (!room || (room.width > 0 && room.height > 0))) {
    // The preset's own text rectangle (§20.1.9.22 `rect`) holds the text, the
    // insets within it (Excel's PDFs of preset shapes).
    const [left, top, right, bottom] = shapeTextRect(shape, sw, sh);
    const drawText = (mirrored: boolean) => {
      const tw = Math.max(0, right - left);
      ctx.save();
      // Excel cuts text at the box, not at its insets, where `horzOverflow`
      // is `clip` (§20.1.10.69) or `vertOverflow` is not `overflow`
      // (§20.1.10.84); drawShapeText leaves out whole lines before that.
      const clipX = text.horzOverflow === 'clip' && !shapeTextIsFitted(text);
      const clipY = shapeTextCutsLines(text);
      if (clipX || clipY) {
        const open = 1e5; // px, beyond any canvas
        ctx.beginPath();
        ctx.rect(clipX ? 0 : -open, clipY ? 0 : -open,
          clipX ? sw : 2 * open, clipY ? sh : 2 * open);
        ctx.clip();
      }
      ctx.translate(mirrored ? sw - right : left, top);
      drawShapeText(ctx, text, tw, Math.max(0, bottom - top), cs, cjkFallback);
      ctx.restore();
    };
    if (shape.flipH || shape.flipV) {
      // ECMA-376 §20.1.7.6 flips the geometry; it says nothing of the text.
      // Excel never mirrors a text body: flipH leaves it as unflipped, and
      // flipV turns it 180 degrees about the frame centre (anchor and insets
      // turn with it), so both flips equal flipV. Observed in Excel for Mac
      // exports of the stacked WordArt controls (#1668) and of the public
      // specimen xlsx-030 (#2533: horz, vert, vert270 and eaVert, each with
      // flipH, flipV, both, and rot 30 with flipH). The angle rot + 180·flipV
      // is the same for both decompositions of one reflected matrix
      // (rot θ + flipH equals rot θ+180 + flipV), so the parser's flattened
      // group flips apply as they are. This differs from PowerPoint's
      // readable-half-plane rule (pptx shapeTextRotation). Cancel the shape
      // mirror, keeping the authored rotation, then turn for flipV.
      ctx.save();
      ctx.translate(sw / 2, sh / 2);
      ctx.scale(shape.flipH ? -1 : 1, shape.flipV ? -1 : 1);
      if (shape.flipV) ctx.rotate(Math.PI);
      ctx.translate(-sw / 2, -sh / 2);
      // The rectangle flips with the outline (§20.1.7.6). In this turned frame
      // its height is where flipV put it, and its side is mirrored when just
      // one of the flips applies.
      drawText(shape.flipH !== shape.flipV);
      ctx.restore();
    } else {
      drawText(false);
    }
  }
  ctx.restore();
}

function shapeTextRect(shape: ShapeInfo, sw: number, sh: number): readonly number[] {
  return (shape.geom.type === 'preset'
    && getPresetTextRect(shape.geom.name, sw, sh, shape.geom.adj)) || [0, 0, sw, sh];
}

/** How far a preset's paths and its text rectangle may lie outside its box. The
 * tails of callouts and other adjusted points do, by up to half the longer side
 * plus what the adjust values, in 100,000ths of a side, add up to. */
export function presetReach(width: number, height: number, adj: readonly (number | null)[] = []): number {
  return Math.max(width, height) * (0.5 + adj.reduce<number>((sum, value) => sum + Math.abs(value ?? 0), 0) / 100_000);
}

/** Whether a shape shows something at a point of its own unturned frame: its
 * fill, its line (solid; with two extra logical pixels per side for a line or
 * until a path shows the fill), its text rectangle when it has text, or its picture. A
 * fill counts whatever its opacity. Elsewhere what lies below is seen. */
export function hitSpreadsheetShape(
  ctx: CanvasRenderingContext2D, shape: ShapeInfo,
  width: number, height: number, scale: number, x: number, y: number,
): boolean {
  if (!(width >= 0 && height >= 0 && (width > 0 || height > 0))) return false;
  const inRect = ([left, top, right, bottom]: readonly number[], margin = 0): boolean =>
    x >= left - margin && x <= right + margin && y >= top - margin && y <= bottom + margin;
  if (shape.geom.type === 'image') return inRect([0, 0, width, height]);
  const tolerance = 2;
  const strokeScale = shapeStrokeScale(scale);
  const stroke = shapeStroke(shape);
  let lineWidth = 0;
  let reach = 0;
  const endExtent = (end: Stroke['headEnd']): number =>
    stroke && end ? lineEndPaintExtent(end, stroke, strokeScale, EMU_PER_PT) : 0;
  if (stroke) {
    applyStroke(ctx, stroke, strokeScale);
    ctx.setLineDash([]);
    lineWidth = ctx.lineWidth;
    reach = tolerance + Math.max(
      (lineWidth / 2 + tolerance) * ctx.miterLimit, endExtent(stroke.headEnd), endExtent(stroke.tailEnd));
  }
  // Building the path costs far more than this. A custom path may lead anywhere.
  if (shape.geom.type === 'preset'
    && !inRect([0, 0, width, height], reach + presetReach(width, height, shape.geom.adj))) return false;
  if (shape.text?.paragraphs.some(({ runs }) => runs.some((run) => run.type === 'math'
    || (run.type === 'text' && run.text.trim() !== ''))) && inRect(shapeTextRect(shape, width, height))) return true;
  const filled = Boolean(shape.fill || shape.fillColor);
  if (!filled && !stroke) return false;
  // The one path of these has a fill, but no area.
  const line = shape.isConnector
    || (shape.geom.type === 'preset' && /^line(inv)?$/i.test(shape.geom.name));
  const hitsEnd = (tip: LineEndAnchors['start'], end: Stroke['headEnd']): boolean => {
    const extent = tip ? endExtent(end) : 0;
    return !!tip && extent > 0 && Math.hypot(x - tip.x, y - tip.y) <= extent + tolerance;
  };
  let hit = false;
  let filledArea = false;
  drawShape(ctx, shape, 0, 0, width, height, scale, undefined, undefined, undefined, {
    fill: (rule) => {
      if (!filled) return;
      filledArea ||= !line;
      hit ||= ctx.isPointInPath(x, y, rule);
    },
    stroke: (lineEnds) => {
      if (!stroke) return;
      ctx.lineWidth = lineWidth + (filledArea ? 0 : 2 * tolerance);
      hit ||= lineEnds
        ? hitsEnd(lineEnds.start, stroke.headEnd) || hitsEnd(lineEnds.end, stroke.tailEnd)
        : ctx.isPointInStroke(x, y);
    },
  });
  ctx.beginPath();
  return hit;
}

function shapeStroke(shape: ShapeInfo): Stroke | null {
  if (!shape.strokeColor || shape.strokeWidth <= 0) return null;
  return {
    color: shape.strokeColor,
    width: shape.strokeWidth,
    ...(shape.strokeFill ? { fill: shape.strokeFill } : {}),
    ...(shape.strokeDashStyle ? { dashStyle: shape.strokeDashStyle } : {}),
    ...(shape.strokeCustomDash?.length ? { customDash: shape.strokeCustomDash } : {}),
    ...(shape.strokeLineCap ? { lineCap: shape.strokeLineCap } : {}),
    ...(shape.strokeLineJoin ? { lineJoin: shape.strokeLineJoin } : {}),
    ...(shape.strokeMiterLimit !== undefined ? { miterLimit: shape.strokeMiterLimit } : {}),
    ...(shape.strokeAlignment ? { alignment: shape.strokeAlignment } : {}),
    ...(shape.strokeCmpd ? { cmpd: shape.strokeCmpd } : {}),
    ...(shape.strokeHeadEnd ? { headEnd: shape.strokeHeadEnd } : {}),
    ...(shape.strokeTailEnd ? { tailEnd: shape.strokeTailEnd } : {}),
  };
}

/**
 * EMU → canvas-unit factor for a drawing's outline (`a:ln@w`, ECMA-376
 * §20.1.2.2.24, an EMU length) and the line-end sizes derived from it
 * (§20.1.8.38 / §20.1.8.57 `a:headEnd` / `a:tailEnd`, multiples of the line
 * width). Shape geometry is laid out in zoomed CSS px (anchor EMU × `cs` /
 * EMU_PER_PX), so the outline takes the same factor and scales with the sheet
 * zoom like the shape it outlines; dash patterns are multiples of the
 * resolved width and follow it. Device pixel ratio stays in the canvas
 * transform and is not folded in here. Hairline policy (shared with PPTX, which
 * passes its render scale the same way): core's stroke resolver floors the
 * painted width at 0.5 canvas units, independent of zoom, so a thin line stays
 * visible when zoomed out. Line-end sizes keep core's absolute 2 pt base,
 * which scales with zoom through this factor. Cell borders and grid lines
 * follow their own zoom-independent policy and do not use this.
 */
function shapeStrokeScale(cs: number): number {
  return cs / EMU_PER_PX;
}

function strokeShapePath(
  ctx: CanvasRenderingContext2D,
  shape: ShapeInfo,
  width: number,
  height: number,
  cs: number,
): void {
  const stroke = shapeStroke(shape);
  if (!stroke) return;
  applyStroke(ctx, stroke, shapeStrokeScale(cs));
  // Match DOCX/PPTX stroke hosts: use the authored box, not the fill-bearing
  // silhouette (which excludes decorative paths that may still be stroked).
  // Shade coordinates use that host box; raster coverage comes from the
  // recorded stroke path, including its actual transformed caps and joins.
  if (stroke.fill) {
    const paint = resolveFill(
      stroke.fill, ctx, 0, 0, width, height, shape.rot, PT_TO_PX * cs,
      axisAlignedPatternTransform(shape, width, height),
      undefined, currentStrokeBounds(ctx),
    );
    if (paint) ctx.strokeStyle = paint;
  }
  ctx.stroke();
}
