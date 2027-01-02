import {
  autoContrastColor,
  canvasFontString,
  gridStepsWithin,
  withVertFeature,
} from '@silurus/ooxml-core';
import { restoreCanvasLanguage, saveCanvasState, selectCanvasLanguage } from '@silurus/ooxml-core/internal/canvas-language';
import { fillRetainedText, strokeRetainedText } from './canvas-text-fill.js';
import { paintTextEffects, towardsWhite } from './canvas-text-effects.js';
import { paintSpanDraws } from './paint-span-draws.js';
import type { DrawingLayout, LayoutRect, Matrix2DData, PaintNode, ParagraphLayout, TabPlacement, TextBoxLayout } from '../layout/types.js';
import type { CanvasPaintContext, PaintCanvas2D } from './types.js';
import { paintDrawingLayout } from './canvas-drawing.js';
import { paintRetainedResource } from './canvas-resource.js';
import { paintTableLayout } from './canvas-table.js';
import { oneDevicePixelCssWidth, paintParagraphBorders, paintStrokeSegment } from './canvas-border.js';
import {
  composeAffine,
  scaleAffine,
  translationAffine,
} from './affine.js';
import { canvasPaintFrame } from './deferred-paint-frame.js';
import { applyCanvasTransform } from './canvas-transform.js';

function validateTextSlices(placement: import('../layout/types.js').TextPlacement): void {
  const optionalGlyph = placement.optionalHyphenGlyph === true;
  if (optionalGlyph && (placement.text !== '-' || placement.clusters.length !== 1
    || placement.paintOps.length !== 1 || placement.paintOps[0]?.text !== '-')) {
    throw new Error('Invalid retained optional hyphen glyph');
  }
  if ((optionalGlyph ? 0 : placement.text.length) !== placement.range.end - placement.range.start) {
    throw new Error('UTF-16 text range is inconsistent');
  }
  if (placement.clusters.length === 0) {
    throw new Error('Retained glyph slices are incomplete (clusters)');
  }
  let cursor = placement.range.start;
  for (const cluster of placement.clusters) {
    const { advancePt, offset, range } = cluster;
    if (
      !Number.isFinite(advancePt)
      || !Number.isFinite(offset.xPt) || !Number.isFinite(offset.yPt)
      || range.start !== cursor || (optionalGlyph ? range.end !== range.start : range.end <= range.start)
      || range.end > placement.range.end
    ) {
      throw new Error(
        `Retained glyph slices are incomplete (cluster range ${cursor}:${range.start}-${range.end}/${placement.range.end}; advance ${advancePt}; offset ${offset.xPt},${offset.yPt})`,
      );
    }
    cursor = range.end;
  }
  if (cursor !== placement.range.end) {
    throw new Error(`Retained glyph slices are incomplete (cluster end ${cursor}/${placement.range.end})`);
  }
  if (placement.paintOps.length === 0) {
    throw new Error('Retained glyph slices are incomplete (paint ops)');
  }
  let previousEnd = placement.range.start;
  for (const op of placement.paintOps) {
    const invalidTextMapping = !optionalGlyph && op.sourceMapping !== 'kashida'
      && op.text.length !== op.range.end - op.range.start;
    const invalidGeometry = !Number.isFinite(op.offset.xPt) || !Number.isFinite(op.offset.yPt)
      || (op.glyphOffsetPt !== undefined
        && (!Number.isFinite(op.glyphOffsetPt.xPt) || !Number.isFinite(op.glyphOffsetPt.yPt)))
      || (op.blockAxisInkBounds !== undefined
        && (!Number.isFinite(op.blockAxisInkBounds.startPt)
          || !Number.isFinite(op.blockAxisInkBounds.endPt)
          || op.blockAxisInkBounds.endPt < op.blockAxisInkBounds.startPt))
      || !Number.isFinite(op.letterSpacingPt)
      || !Number.isFinite(op.scaleX) || op.scaleX <= 0
      || (op.scaleY !== undefined && (!Number.isFinite(op.scaleY) || op.scaleY <= 0));
    const invalidRange = op.range.start !== previousEnd
      || (optionalGlyph ? op.range.end !== op.range.start : op.range.end <= op.range.start)
      || op.range.end > placement.range.end;
    if (invalidTextMapping || invalidGeometry || invalidRange) {
      throw new Error(
        `Retained glyph slices are incomplete (${invalidTextMapping ? 'text' : invalidGeometry ? 'geometry' : `range ${previousEnd}:${op.range.start}-${op.range.end}/${placement.range.end}`})`,
      );
    }
    previousEnd = op.range.end;
  }
  const trailing = optionalGlyph ? '' : placement.text.slice(previousEnd - placement.range.start);
  if (trailing !== '' && !/^\s+$/u.test(trailing)) {
    throw new Error(`Retained glyph slices are incomplete (paint end ${previousEnd}/${placement.range.end})`);
  }
}

function resolvedTextColor(
  color: import('../layout/types.js').TextColorPolicy,
  context: CanvasPaintContext,
): string {
  if (color.kind === 'explicit') return color.color;
  if (color.kind === 'auto') return autoContrastColor(color.background ?? '#FFFFFF');
  return context.defaultTextColor ?? '#000000';
}

function textColor(
  placement: import('../layout/types.js').TextPlacement,
  context: CanvasPaintContext,
): string {
  return resolvedTextColor(placement.color, context);
}

/** The leader glyphs of a tab, on the grid from the page edge where layout asks
 * for it (TabPlacement leaderGrid). In a turned frame (a turned cell or text
 * box, a vertical section) they stay where layout put them, counted from the
 * origin of the coordinates of their line. */
function leaderGlyphsOnPage(
  { leaderGlyphs = [], leaderGrid, bounds }: TabPlacement,
  context: CanvasPaintContext,
): NonNullable<TabPlacement['leaderGlyphs']> {
  const pointToCss = context.pointToCss ?? scaleAffine(context.scale);
  if (!leaderGrid || !bounds || pointToCss.b !== 0 || pointToCss.c !== 0) return leaderGlyphs;
  const { advancePt, glyph } = leaderGrid;
  return gridStepsWithin(bounds.xPt, bounds.widthPt, advancePt, -pointToCss.e / pointToCss.a)
    .map((xPt) => ({ ...glyph, origin: { ...glyph.origin, xPt } }));
}

function paintRetainedGlyph(
  operation: import('../layout/types.js').RetainedGlyphPaintOperation,
  context: CanvasPaintContext,
  upright = false,
): void {
  const { ctx } = context;
  if (operation.turnedColumn) {
    // A rightVertical guide column: paint in a tbRl line's frame, whose
    // inline axis runs down the page and block axis toward the left.
    const lang = operation.fontRoute.lang;
    if (lang === undefined) ctx.save();
    else saveCanvasState(ctx, lang);
    ctx.translate(operation.origin.xPt, operation.origin.yPt);
    ctx.rotate(Math.PI / 2);
    const { turnedColumn: _turned, ...unturned } = operation;
    paintRetainedGlyph({ ...unturned, origin: { xPt: 0, yPt: 0 } }, context, false);
    ctx.restore();
    return;
  }
  ctx.fillStyle = resolvedTextColor(operation.color, context);
  const font = canvasFontString(
    operation.fontRoute,
    operation.fontSizePt,
    operation.fontWeight,
    operation.fontStyle,
  );
  ctx.font = font;
  const previousKerning = ctx.fontKerning;
  if (operation.kerning) ctx.fontKerning = operation.kerning;
  const lang = operation.fontRoute.lang;
  const previousLang = lang === undefined ? undefined : selectCanvasLanguage(ctx, lang);
  const offsetXPt = operation.glyphOffsetPt?.xPt ?? 0;
  const offsetYPt = operation.glyphOffsetPt?.yPt ?? 0;
  if (operation.glyphOrientation === 'upright' || operation.glyphOrientation === 'rotate') {
    // WORD_VERTICAL_RUBY_UPRIGHT_GUIDE: a planned vertical guide cell paints
    // centred on its origin exactly like a base cell of that orientation.
    if (lang === undefined) ctx.save();
    else saveCanvasState(ctx, lang);
    ctx.translate(operation.origin.xPt, operation.origin.yPt);
    if (operation.glyphOrientation === 'upright') ctx.rotate(-Math.PI / 2);
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    const draw = (): void => fillRetainedText(context, font, operation.text, offsetXPt, offsetYPt, lang);
    if (operation.verticalFeature) withVertFeature(ctx as CanvasRenderingContext2D, draw);
    else draw();
    ctx.restore();
  } else if (operation.glyphOrientation === 'sideways') {
    fillRetainedText(context, font, operation.text,
      operation.origin.xPt + offsetXPt, operation.origin.yPt + offsetYPt, lang);
  } else if (upright) {
    if (lang === undefined) ctx.save();
    else saveCanvasState(ctx, lang);
    ctx.translate(operation.origin.xPt, operation.origin.yPt);
    ctx.rotate(-Math.PI / 2);
    fillRetainedText(context, font, operation.text, 0, 0, lang);
    ctx.restore();
  } else {
    fillRetainedText(context, font, operation.text, operation.origin.xPt, operation.origin.yPt, lang);
  }
  if (operation.kerning) ctx.fontKerning = previousKerning;
  if (lang !== undefined) restoreCanvasLanguage(ctx, previousLang);
}

function paintRetainedMarkPath(
  path: import('../layout/types.js').RetainedMarkPath,
  context: CanvasPaintContext,
): void {
  const { ctx } = context;
  ctx.beginPath();
  if (path.points.length > 0) {
    const first = path.points[0]!;
    ctx.moveTo(first.xPt, first.yPt);
    for (const point of path.points.slice(1)) ctx.lineTo(point.xPt, point.yPt);
  }
  if (path.stroke !== null) {
    ctx.strokeStyle = path.stroke;
    ctx.lineWidth = path.strokeWidthPt;
    ctx.stroke();
  }
  if (path.fill !== null) {
    ctx.fillStyle = path.fill;
    ctx.fill();
  }
}

function textBoxesForDrawing(
  node: ParagraphLayout,
  drawing: import('../layout/types.js').DrawingLayout,
): readonly TextBoxLayout[] {
  if (!drawing.textBoxIds?.length) return [];
  const textBoxesById = new Map(node.textBoxes.map((textBox) => [textBox.id, textBox]));
  return drawing.textBoxIds.flatMap((id) => {
    const textBox = textBoxesById.get(id);
    return textBox ? [textBox] : [];
  });
}

function clipRect(ctx: PaintCanvas2D, bounds: LayoutRect): void {
  ctx.beginPath();
  ctx.rect(bounds.xPt, bounds.yPt, bounds.widthPt, bounds.heightPt);
  ctx.clip();
}

// A drawing and its stories share transforms. A page-positioned story
// shape can leave the paragraph's clips while keeping that drawing frame.
type DrawingPaintScope = (paint: (context: CanvasPaintContext) => void, storyAnchor?: true) => void;

export function paintDrawingWithOwnedTextBoxes(
  drawing: DrawingLayout,
  textBoxes: readonly TextBoxLayout[],
  context: CanvasPaintContext,
  hostParagraphClip?: LayoutRect,
  storyAnchorClip?: LayoutRect,
): void {
  paintDrawingInScope(drawing, textBoxes, (paint, storyAnchor) => {
    const clip = storyAnchor ? storyAnchorClip : hostParagraphClip;
    if (clip) {
      canvasPaintFrame(context.ctx, () => clipRect(context.ctx, clip))(() => paint(context))();
    } else paint(context);
  });
}

function paintDrawingInScope(
  drawing: DrawingLayout,
  textBoxes: readonly TextBoxLayout[],
  scope: DrawingPaintScope,
): void {
  const drawingScope: DrawingPaintScope = (paint, storyAnchor) => scope((context) => {
    const translation = context.layoutTranslationPt;
    const undoX = drawing.anchorLayer?.horizontalOwnership === 'page'
      ? -(translation?.xPt ?? 0) : 0;
    const undoY = drawing.anchorLayer?.verticalOwnership === 'page'
      ? -(translation?.yPt ?? 0) : 0;
    const transform = drawing.orientation === 'upright-physical' ? drawing.transform : undefined;
    if (drawing.orientation === 'upright-physical' && !transform) {
      throw new Error('Upright physical drawing requires its retained logical transform');
    }
    if (undoX === 0 && undoY === 0 && !transform) {
      paint(context);
      return;
    }
    const frame = canvasPaintFrame(context.ctx, () => {
      if (undoX !== 0 || undoY !== 0) context.ctx.translate(undoX, undoY);
      if (transform) applyCanvasTransform(context.ctx, transform);
    });
    const undone = composeAffine(context.pointToCss ?? scaleAffine(context.scale), translationAffine(undoX, undoY));
    const pointToCss = transform ? composeAffine(undone, transform) : undone;
    frame(() => paint({ ...context, pointToCss }))();
  }, storyAnchor);
  drawingScope((context) => paintDrawingLayout(drawing, context));
  for (const textBox of textBoxes) {
    paintTextBoxInScope(textBox, (paint, storyAnchor) => drawingScope(
      (context) => paint({ ...context, omitAnchoredDrawings: false }),
      storyAnchor,
    ));
  }
}

/** The retained `lineFrame` contract (layout/types.ts ParagraphLayout):
 * a `block-reflected` line paints reflected across its own block band. */
function lineFrameMatrix(
  node: ParagraphLayout,
  line: ParagraphLayout['lines'][number],
  context: CanvasPaintContext,
): Matrix2DData | null {
  if (node.lineFrame !== 'block-reflected' || context.lineFramed) return null;
  return { a: 1, b: 0, c: 0, d: -1, e: 0, f: 2 * line.bounds.yPt + line.bounds.heightPt };
}

/** WORD_CELL_CONTENT_CLIP: paints the placements `[start, end)` of a line,
 * and the ground of the whole line when `ground` is set. */
type LinePlacementRun = Readonly<{ start: number; end: number; ground: boolean }>;

type LinePlacement = ParagraphLayout['lines'][number]['placements'][number];

function placementHasBackground(placement: LinePlacement): placement is Extract<LinePlacement, { kind: 'text' }> {
  return placement.kind === 'text' && placement.hidden !== true
    && (placement.highlightFragments !== undefined || !!placement.background || !!placement.highlight);
}

/** What lies beneath all glyphs, marks and rules of a line: its bar-tab rules
 * and the backgrounds of its runs (WORD_LINE_BACKGROUND_ORDER). */
function paintLineGround(line: ParagraphLayout['lines'][number], context: CanvasPaintContext): void {
  const { ctx } = context;
  for (const rule of line.barTabRules ?? []) {
    paintStrokeSegment(rule, context, oneDevicePixelCssWidth(context));
  }
  for (const placement of line.placements) {
    if (!placementHasBackground(placement)) continue;
    // ECMA-376 Part 1 §17.3.2.15: run highlighting supersedes shading.
    if (placement.highlightFragments) {
      for (const fragment of placement.highlightFragments) {
        ctx.fillStyle = fragment.color;
        ctx.fillRect(fragment.rect.xPt, fragment.rect.yPt, fragment.rect.widthPt, fragment.rect.heightPt);
      }
    } else {
      ctx.fillStyle = placement.highlight ?? placement.background ?? '#000000';
      ctx.fillRect(placement.bounds.xPt, placement.bounds.yPt, placement.bounds.widthPt, placement.bounds.heightPt);
    }
  }
}

function paintLineContents(
  line: ParagraphLayout['lines'][number],
  context: CanvasPaintContext,
  run?: LinePlacementRun,
): void {
  const { ctx } = context;
  if (run?.ground ?? true) paintLineGround(line, context);
  const placements = run ? line.placements.slice(run.start, run.end) : line.placements;
  for (const placement of placements) {
    // A hidden numbering label keeps its geometry but paints nothing.
    if ((placement.kind === 'text' || placement.kind === 'resource') && placement.hidden === true) continue;
    if (placement.kind === 'resource') {
      if (!context.resources) {
        throw new Error(`Missing retained resource painter for ${placement.resourceKey}`);
      }
      const lineClip = placement.lineClip;
      if (lineClip) {
        // WORD_INLINE_ROTATED_PICTURE_LINE_CLIP: a band as wide as any turn
        // of the resource about its centre, cut at the line box.
        const { xPt, yPt, widthPt, heightPt } = placement.bounds;
        const reach = Math.hypot(widthPt, heightPt);
        ctx.save();
        ctx.beginPath();
        ctx.rect(xPt + widthPt / 2 - reach, yPt + lineClip.topPt, 2 * reach, Math.max(0, lineClip.bottomPt - lineClip.topPt));
        ctx.clip();
      }
      if (context.textBoxVerticalMode) {
        const rotation = context.textBoxVerticalMode === 'vert270' ? Math.PI / 2 : -Math.PI / 2;
        ctx.save();
        ctx.translate(
          placement.bounds.xPt + placement.bounds.widthPt / 2,
          placement.bounds.yPt + placement.bounds.heightPt / 2,
        );
        ctx.rotate(rotation);
        paintRetainedResource(
          placement.resourceKey,
          placement.resourceKind,
          {
            xPt: -placement.bounds.heightPt / 2,
            yPt: -placement.bounds.widthPt / 2,
            widthPt: placement.bounds.heightPt,
            heightPt: placement.bounds.widthPt,
          },
          placement.orientation,
          context,
        );
        ctx.restore();
      } else {
        paintRetainedResource(
          placement.resourceKey,
          placement.resourceKind,
          placement.bounds,
          placement.orientation,
          context,
        );
      }
      if (lineClip) ctx.restore();
      continue;
    }
    if (placement.kind === 'tab') {
      if (placement.leader !== 'none') {
        if (!placement.leaderGlyphs) {
          throw new Error('Retained tab leader geometry is missing');
        }
        for (const operation of leaderGlyphsOnPage(placement, context)) paintRetainedGlyph(operation, context);
      }
      for (const decoration of placement.decorations ?? []) {
        paintStrokeSegment(decoration, context);
      }
      continue;
    }
    if (placement.kind !== 'text') continue;
    validateTextSlices(placement);
    if (placement.unsupportedGeometry?.length) {
      throw new Error(
        `Unsupported retained typography geometry: ${placement.unsupportedGeometry.join(', ')}`,
      );
    }
    const color = textColor(placement, context);
    ctx.fillStyle = color;
    const font = canvasFontString(
      placement.fontRoute,
      placement.fontSizePt,
      placement.fontWeight,
      placement.fontStyle,
    );
    ctx.font = font;
    ctx.textAlign = 'left';
    ctx.textBaseline = 'alphabetic';
    const previousLetterSpacing = ctx.letterSpacing;
    const previousKerning = ctx.fontKerning;
    // The route's language is part of what layout measured; draw in it too.
    // Untagged routes (no language) save and draw exactly as before.
    const lang = placement.fontRoute.lang;
    // An untagged route takes the direct path: no language helper is called.
    const previousLang = lang === undefined ? undefined : selectCanvasLanguage(ctx, lang);
    // One pass draws every operation, shifted by (shiftXPt, shiftYPt) and
    // filled or stroked; run effects (§17.3.2.13/.18/.23/.31) draw several.
    const paintOperation = (
      op: (typeof placement.paintOps)[number], shiftXPt: number, shiftYPt: number, stroke: boolean,
    ): void => {
      const drawText = stroke ? strokeRetainedText : fillRetainedText;
      // §17.3.3.29: an unselected optional hyphen must not affect display.
      // Strip only the paint string, preserving all retained UTF-16 source
      // ranges for slicing, hit testing and selection. Keep one contextual
      // draw even for cs runs containing literal U+00AD (Firefox otherwise
      // gives it native letterSpacing). Selected breaks already contain '-'.
      const text = op.text.replace(/\u00AD/gu, '');
      if (text.length === 0) return;
      ctx.direction = op.direction;
      ctx.fontKerning = op.kerning;
      const originXPt = placement.origin.xPt + op.offset.xPt + shiftXPt;
      const originYPt = placement.origin.yPt + op.offset.yPt + shiftYPt;
      const glyphOffsetXPt = op.glyphOffsetPt?.xPt ?? 0;
      const glyphOffsetYPt = op.glyphOffsetPt?.yPt ?? 0;
      const drawAlong = (xPt: number, yPt: number): void => {
        if (!op.joinedPieces) {
          drawText(context, font, text, xPt, yPt, lang);
          return;
        }
        ctx.letterSpacing = '0px';
        ctx.direction = 'rtl';
        for (const piece of op.joinedPieces) {
          drawText(context, font, piece.text, xPt + piece.offsetPt / op.scaleX, yPt, lang);
        }
      };
      if (op.glyphOrientation === 'upright') {
        if (lang === undefined) ctx.save();
        else saveCanvasState(ctx, lang);
        ctx.translate(originXPt, originYPt);
        ctx.rotate(-Math.PI / 2);
        // The enclosing vertical page transform maps the run's advance axis
        // onto physical Y. After counter-rotation, w:w therefore scales the
        // glyph-local Y axis, matching the acquisition-time cell advance.
        if (op.scaleX !== 1 || op.scaleY !== undefined) {
          if (op.writingMode === 'vertical-rl') ctx.scale(1, op.scaleX);
          else ctx.scale(op.scaleX, op.scaleY ?? 1);
        }
        ctx.textAlign = 'center';
        ctx.textBaseline = op.glyphBaseline ?? 'middle';
        ctx.letterSpacing = `${op.letterSpacingPt}px`;
        const draw = (): void => drawText(context, font, text, glyphOffsetXPt, glyphOffsetYPt, lang);
        if (op.verticalFeature) {
          withVertFeature(ctx as CanvasRenderingContext2D, draw);
        }
        else draw();
        ctx.restore();
      } else if (op.glyphOrientation === 'rotate') {
        if (lang === undefined) ctx.save();
        else saveCanvasState(ctx, lang);
        ctx.translate(originXPt, originYPt);
        if (op.scaleX !== 1) ctx.scale(op.scaleX, 1);
        ctx.textAlign = 'center';
        ctx.textBaseline = 'middle';
        ctx.letterSpacing = `${op.letterSpacingPt / op.scaleX}px`;
        drawText(context, font, text, glyphOffsetXPt, glyphOffsetYPt, lang);
        ctx.restore();
      } else if (op.scaleX !== 1) {
        if (lang === undefined) ctx.save();
        else saveCanvasState(ctx, lang);
        ctx.translate(originXPt + glyphOffsetXPt, originYPt + glyphOffsetYPt);
        ctx.scale(op.scaleX, 1);
        ctx.letterSpacing = `${op.letterSpacingPt / op.scaleX}px`;
        drawAlong(0, 0);
        ctx.restore();
      } else {
        ctx.letterSpacing = `${op.letterSpacingPt}px`;
        drawAlong(originXPt + glyphOffsetXPt, originYPt + glyphOffsetYPt);
      }
    };
    const paintPass = (shiftXPt: number, shiftYPt: number, stroke: boolean): void => {
      for (const op of placement.paintOps) paintOperation(op, shiftXPt, shiftYPt, stroke);
    };
    if (placement.paintSpans) {
      // FORMATTING_SEAM_NO_BREAK: one shaped text in several runs' colours.
      // An operation within one paint is drawn as it is; one that holds
      // several is drawn once for each, clipped to that paint's stretches.
      // (Farther than any ink reaches from its piece.)
      const openPt = 1e5;
      // A clip edge inside the text lies on a device pixel boundary where the
      // text runs along a device axis: an antialiased edge would cover its
      // pixels in part from both sides and let the background through ink
      // that crosses it. The edge moves by half a pixel at most. Where an em
      // is only a few pixels along the line (a page drawn small, text scaled
      // to a sliver) that is more than a thin letter's ink and could give all
      // of it to the neighbour's paint: there the edge stays where it is.
      const minimumEmPixels = 8;
      let deviceAxis: readonly [number, number] | null | undefined;
      const onDevicePixel = (xPt: number, scaleX: number): number => {
        if (deviceAxis === undefined) {
          const matrix = ctx.getTransform?.();
          deviceAxis = !matrix ? null
            : matrix.b === 0 && matrix.c === 0 && matrix.a !== 0 ? [matrix.a, matrix.e]
              : matrix.a === 0 && matrix.d === 0 && matrix.b !== 0 ? [matrix.b, matrix.f]
                : null;
        }
        return deviceAxis && Math.abs(deviceAxis[0]) * placement.fontSizePt * scaleX >= minimumEmPixels
          ? (Math.round(deviceAxis[0] * xPt + deviceAxis[1]) - deviceAxis[1]) / deviceAxis[0] : xPt;
      };
      const spans = placement.paintSpans;
      const colors = spans.map((span) => resolvedTextColor(span.color, context));
      /** By tint, then span: the pass's fill colour. */
      const tinted = new Map<number, string[]>();
      // The draws keep the order of the operations in every pass, so glyphs
      // that overlap lie over each other as those of one run do.
      const spanPass = (shiftXPt: number, shiftYPt: number, stroke: boolean, tint?: number): void => {
        let fills = colors;
        if (tint !== undefined) {
          fills = tinted.get(tint) ?? colors.map((spanColor) => towardsWhite(context, spanColor, tint));
          tinted.set(tint, fills);
        }
        for (const draw of paintSpanDraws(placement)) {
          const op = placement.paintOps[draw.op]!;
          if (stroke) ctx.strokeStyle = colors[draw.span]!;
          else ctx.fillStyle = fills[draw.span]!;
          if (!draw.clip) {
            paintOperation(op, shiftXPt, shiftYPt, stroke);
            continue;
          }
          if (lang === undefined) ctx.save();
          else saveCanvasState(ctx, lang);
          ctx.beginPath();
          for (const { fromPt, toPt } of draw.clip) {
            const leftPt = fromPt === undefined ? placement.bounds.xPt - openPt
              : onDevicePixel(placement.bounds.xPt + fromPt + shiftXPt, op.scaleX);
            const rightPt = toPt === undefined ? placement.bounds.xPt + openPt
              : onDevicePixel(placement.bounds.xPt + toPt + shiftXPt, op.scaleX);
            ctx.rect(leftPt, placement.bounds.yPt - openPt, rightPt - leftPt, placement.bounds.heightPt + 2 * openPt);
          }
          ctx.clip();
          paintOperation(op, shiftXPt, shiftYPt, stroke);
          ctx.restore();
        }
      };
      if (placement.textEffects) paintTextEffects(placement.textEffects, colors[0]!, context, spanPass);
      else spanPass(0, 0, false);
    } else if (placement.textEffects) paintTextEffects(placement.textEffects, color, context, paintPass);
    else paintPass(0, 0, false);
    ctx.letterSpacing = previousLetterSpacing || '0px';
    ctx.fontKerning = previousKerning;
    if (lang !== undefined) restoreCanvasLanguage(ctx, previousLang);
    if (placement.ruby) {
      const uprightRuby = context.textBoxVerticalMode === 'eaVert'
        || context.textBoxVerticalMode === 'mongolianVert';
      for (const operation of placement.ruby.paintOps) {
        paintRetainedGlyph(operation, context, uprightRuby);
      }
    }
    for (const operation of placement.emphasis?.glyphs ?? []) {
      paintRetainedGlyph(operation, context);
    }
    for (const path of placement.emphasis?.paths ?? []) paintRetainedMarkPath(path, context);
    for (const decoration of placement.decorations) paintStrokeSegment(decoration, context);
    for (const border of placement.runBorderFragments ?? []) paintStrokeSegment(border, context);
  }
}

function paragraphHasPagePositionedStoryAnchors(node: ParagraphLayout): boolean {
  return node.textBoxes.some((box) => someStoryPagePositionedAnchor(box.story.blocks, () => true));
}

/** WORD_CELL_CONTENT_CLIP: a cell paragraph has content outside the cell's
 * content clip (VML pictures, or anchored drawings this paint owns). Without
 * it the whole paragraph is painted under the clip. */
export function paragraphEscapesCellClip(node: ParagraphLayout, omitAnchoredDrawings: boolean | undefined): boolean {
  return (!omitAnchoredDrawings && node.drawings.some((drawing) => drawing.anchorLayer))
    || paragraphHasPagePositionedStoryAnchors(node)
    || node.lines.some((line) => line.placements.some((placement) =>
      (placement.kind === 'resource' || placement.kind === 'drawing') && placement.escapesCellClip === true));
}

function paintParagraphContents(
  node: ParagraphLayout,
  clipContext: CanvasPaintContext,
  paragraphClip?: ParagraphLayout['clipBounds'],
): void {
  const cellClip = clipContext.cellContentClip;
  const context = cellClip ? { ...clipContext, cellContentClip: undefined } : clipContext;
  const { ctx } = context;
  const clipped = (paint: () => void, useCellClip = true): void => {
    const cellBounds = useCellClip ? cellClip : undefined;
    if (!paragraphClip && !cellBounds) {
      paint();
      return;
    }
    canvasPaintFrame(ctx, () => {
      if (paragraphClip) clipRect(ctx, paragraphClip);
      if (cellBounds) clipRect(ctx, cellBounds);
    })(paint)();
  };
  const drawingScope = (useCellClip: boolean): DrawingPaintScope => (paint, storyAnchor) => {
    if (storyAnchor) paint(context);
    else clipped(() => paint(context), useCellClip);
  };
  const ownedTextBoxIds = new Set(node.drawings.flatMap((drawing) => drawing.textBoxIds ?? []));
  const paintDrawingWithTextBoxes = (drawing: import('../layout/types.js').DrawingLayout): void => {
    if (context.omitPageOwnedAnchoredDrawings && isStoryPagePositionedDrawing(drawing)) return;
    paintDrawingInScope(drawing, textBoxesForDrawing(node, drawing), drawingScope(false));
  };
  const behind = node.drawings
    .filter((drawing) => drawing.anchorLayer?.behindDoc === true)
    .sort((a, b) => a.anchorLayer!.relativeHeight - b.anchorLayer!.relativeHeight
      || a.anchorLayer!.sourceOrder - b.anchorLayer!.sourceOrder);
  if (!context.omitAnchoredDrawings) {
    for (const drawing of behind) paintDrawingWithTextBoxes(drawing);
  }
  // Each clipped group opens a Canvas frame only when it paints something.
  if ((node.lineNumbers?.length ?? 0) > 0 || node.shading) clipped(() => {
    for (const retained of node.lineNumbers ?? []) {
      for (const operation of retained.paintOps) {
        ctx.fillStyle = operation.color;
        ctx.font = operation.font;
        ctx.textAlign = operation.textAlign;
        ctx.textBaseline = 'alphabetic';
        fillRetainedText(context, operation.font, operation.text, operation.origin.xPt, operation.origin.yPt);
      }
    }
    if (node.shading) {
      ctx.fillStyle = node.shading.color;
      const boxes = node.lines.some(line => line.wrapBounds || line.wrapFragments)
        ? node.lines.flatMap(line => line.wrapFragments ?? [line.wrapBounds ?? {
            xPt: node.inkBounds.xPt, yPt: line.bounds.yPt,
            widthPt: node.inkBounds.widthPt, heightPt: line.bounds.heightPt,
          }])
        : [node.paragraphMark?.wrapBounds ?? node.inkBounds];
      for (const box of boxes) ctx.fillRect(box.xPt, box.yPt, box.widthPt, box.heightPt);
    }
  });
  const paintLine = (line: ParagraphLayout['lines'][number], run?: LinePlacementRun): void => {
    const lineFrame = lineFrameMatrix(node, line, context);
    if (!lineFrame) {
      paintLineContents(line, context, run);
      return;
    }
    const lineContext: CanvasPaintContext = {
      ...context,
      lineFramed: true,
      pointToCss: composeAffine(context.pointToCss ?? scaleAffine(context.scale), lineFrame),
    };
    canvasPaintFrame(ctx, () => applyCanvasTransform(ctx, lineFrame))(
      () => paintLineContents(line, lineContext, run),
    )();
  };
  if (!cellClip) {
    for (const line of node.lines) paintLine(line);
  } else {
    // Maximal runs of placements on the same side of the clip, in paint
    // order; consecutive clipped runs, across lines too, share one frame.
    const segments: Array<Readonly<{ line: ParagraphLayout['lines'][number]; run: LinePlacementRun; escapes: boolean }>> = [];
    for (const line of node.lines) {
      // The line's ground is under the clip, never escaping content.
      if ((line.barTabRules?.length ?? 0) > 0 || line.placements.some(placementHasBackground)) {
        segments.push({ line, run: { start: 0, end: 0, ground: true }, escapes: false });
      }
      const escapes = line.placements.map((placement) => placement.kind === 'resource' && placement.escapesCellClip === true);
      for (let start = 0; start < escapes.length;) {
        let end = start + 1;
        while (end < escapes.length && escapes[end] === escapes[start]) end++;
        segments.push({ line, run: { start, end, ground: false }, escapes: escapes[start] === true });
        start = end;
      }
    }
    for (let start = 0; start < segments.length;) {
      let end = start + 1;
      while (end < segments.length && segments[end]!.escapes === segments[start]!.escapes) end++;
      const group = segments.slice(start, end);
      if (group[0]!.escapes) group.forEach(({ line, run }) => paintLine(line, run));
      else clipped(() => group.forEach(({ line, run }) => paintLine(line, run)));
      start = end;
    }
  }
  // Keep authored paragraph-border geometry in retained layout, while matching
  // Word's raster treatment of subpixel rules with at least one device pixel
  // of coverage. Text decorations and run borders retain their own widths.
  if (node.borders.length > 0) clipped(() => paintParagraphBorders(node.borders, context));
  // Placeholders of escaping VML pictures are drawings of their line.
  const escapingDrawingIds = new Set(cellClip ? node.lines.flatMap((line) => line.placements.flatMap(
    (placement) => placement.kind === 'drawing' && placement.escapesCellClip ? [placement.drawingId] : [],
  )) : []);
  paintInlineParagraphDrawings(node, (drawing) => drawingScope(!escapingDrawingIds.has(drawing.id)));
  if (!context.omitAnchoredDrawings) {
    const front = node.drawings
      .filter((drawing) => drawing.anchorLayer && !drawing.anchorLayer.behindDoc)
      .sort((a, b) => a.anchorLayer!.relativeHeight - b.anchorLayer!.relativeHeight
        || a.anchorLayer!.sourceOrder - b.anchorLayer!.sourceOrder);
    for (const drawing of front) paintDrawingWithTextBoxes(drawing);
  }
  for (const textBox of node.textBoxes) {
    if (!ownedTextBoxIds.has(textBox.id)) {
      // A free-standing text-box story owns its descendant anchors.
      paintTextBoxInScope(textBox, (paint, storyAnchor) => drawingScope(true)(
        (context) => paint({ ...context, omitAnchoredDrawings: false }),
        storyAnchor,
      ));
    }
  }
}

function paintInlineParagraphDrawings(
  node: ParagraphLayout,
  scopeForDrawing: (drawing: DrawingLayout) => DrawingPaintScope,
): void {
  // An inline drawing (shape, group, placeholder, preview) is line content:
  // it and the stories it owns paint in its owning line's frame.
  const inlineDrawingLines = new Map<string, ParagraphLayout['lines'][number]>();
  if (node.lineFrame !== undefined) {
    for (const line of node.lines) {
      for (const placement of line.placements) {
        if (placement.kind === 'drawing') inlineDrawingLines.set(placement.drawingId, line);
      }
    }
  }
  for (const drawing of node.drawings.filter((item) => !item.anchorLayer)) {
    const line = inlineDrawingLines.get(drawing.id);
    const around = scopeForDrawing(drawing);
    paintDrawingInScope(drawing, textBoxesForDrawing(node, drawing), (paint, storyAnchor) => around((context) => {
      const lineFrame = line ? lineFrameMatrix(node, line, context) : null;
      if (!lineFrame) {
        paint(context);
        return;
      }
      const lineContext: CanvasPaintContext = {
        ...context,
        lineFramed: true,
        pointToCss: composeAffine(context.pointToCss ?? scaleAffine(context.scale), lineFrame),
      };
      canvasPaintFrame(context.ctx, () => applyCanvasTransform(context.ctx, lineFrame))(
        () => paint(lineContext),
      )();
    }, storyAnchor));
  }
}

/** Paints only retained point geometry. Text acquisition and measurement are not
 * available through this contract, so zoom cannot alter line partitioning. */
export function paintParagraphLayout(node: ParagraphLayout, context: CanvasPaintContext): void {
  if (!node.clipBounds || paragraphHasPagePositionedStoryAnchors(node)) {
    paintParagraphContents(node, context, node.clipBounds);
    return;
  }
  const bounds = node.clipBounds;
  canvasPaintFrame(context.ctx, () => clipRect(context.ctx, bounds))(
    () => paintParagraphContents(node, context),
  )();
}

/** Paints an acquired text box, whose geometry and lines are already retained. */
export function paintTextBoxLayout(node: TextBoxLayout, context: CanvasPaintContext): void {
  paintTextBoxInScope(node, (paint) => paint(context));
}

function paintTextBoxInScope(node: TextBoxLayout, scope: DrawingPaintScope): void {
  // Page-positioned story VML stays in the host frame, outside the box's
  // transform and the paragraph and cell-content clips of the box's host.
  const anchors = storyPagePositionedAnchors(node.story.blocks);
  const paintStoryAnchors = (behindDoc: boolean): void => {
    for (const { owner, drawing } of anchors) {
      if ((drawing.anchorLayer!.behindDoc === true) !== behindDoc) continue;
      scope((context) => {
        if (context.omitAnchoredDrawings) return;
        const documentDefaultTextColor = context.documentDefaultTextColor ?? context.defaultTextColor ?? '#000000';
        paintDrawingWithOwnedTextBoxes(drawing, textBoxesForDrawing(owner, drawing), {
          ...context,
          omitPageOwnedAnchoredDrawings: false,
          documentDefaultTextColor,
          defaultTextColor: node.defaultTextColor ?? documentDefaultTextColor,
        });
      }, true);
    }
  };
  paintStoryAnchors(true);
  scope((context) => paintTextBoxStory(node, context, anchors.length > 0));
  paintStoryAnchors(false);
}

function paintTextBoxStory(node: TextBoxLayout, context: CanvasPaintContext, hasPageAnchors: boolean): void {
  const paintStory = (storyContext: CanvasPaintContext): void => {
    for (const block of node.story.blocks) {
      if (block.kind === 'paragraph') {
        paintParagraphLayout(block, storyContext);
      } else if (block.kind === 'table') {
        paintTableLayout(block, storyContext, block.resolvedFloatingTables ?? []);
      } else {
        throw new Error(`Text-box story contains unsupported retained node: ${block.kind}`);
      }
    }
  };
  const pointToCss = composeAffine(
    context.pointToCss ?? scaleAffine(context.scale),
    node.transform,
  );
  const hasTransform = node.transform.a !== 1
    || node.transform.b !== 0
    || node.transform.c !== 0
    || node.transform.d !== 1
    || node.transform.e !== 0
    || node.transform.f !== 0;
  const transformFrame = canvasPaintFrame(context.ctx, () => {
    if (hasTransform) {
      context.ctx.transform(
        node.transform.a,
        node.transform.b,
        node.transform.c,
        node.transform.d,
        node.transform.e,
        node.transform.f,
      );
    }
  });
  const clipFrame = node.clipBounds || node.clipRects ? canvasPaintFrame(context.ctx, () => {
    context.ctx.beginPath();
    for (const rect of node.clipRects ?? [node.clipBounds!]) {
      context.ctx.rect(rect.xPt, rect.yPt, rect.widthPt, rect.heightPt);
    }
    context.ctx.clip();
  }) : null;
  const documentDefaultTextColor = context.documentDefaultTextColor
    ?? context.defaultTextColor
    ?? '#000000';
  // The story is its own coordinate root (layout/text-index.ts visitTextBox):
  // translations that placed the box's paragraph are not undone inside it.
  const storyContext: CanvasPaintContext = {
    ...context,
    pointToCss,
    layoutTranslationPt: { xPt: 0, yPt: 0 },
    documentDefaultTextColor,
    defaultTextColor: node.defaultTextColor ?? documentDefaultTextColor,
    ...(node.verticalMode ? { textBoxVerticalMode: node.verticalMode } : {}),
    omitPageOwnedAnchoredDrawings: false,
  };
  transformFrame(() => {
    const blocksContext = hasPageAnchors ? { ...storyContext, omitPageOwnedAnchoredDrawings: true } : storyContext;
    if (clipFrame) clipFrame(() => paintStory(blocksContext))();
    else paintStory(blocksContext);
  })();
}


/** Paints an absolute point-space text box into a CSS-pixel canvas viewport. */
export function paintPlacedTextBoxLayout(
  node: TextBoxLayout,
  context: CanvasPaintContext,
): void {
  const frame = canvasPaintFrame(context.ctx, () => context.ctx.scale(context.scale, context.scale));
  const placedContext: CanvasPaintContext = {
    ...context,
    pointToCss: context.pointToCss ?? scaleAffine(context.scale),
  };
  frame(() => paintTextBoxLayout(node, placedContext))();
}

/** Paint a retained paragraph at a page placement using one point-to-CSS transform. */
export function paintPlacedParagraphLayout(
  node: ParagraphLayout,
  placement: Readonly<{ xPt: number; yPt: number }>,
  context: CanvasPaintContext,
): void {
  const dxPt = placement.xPt - node.flowBounds.xPt;
  const dyPt = placement.yPt - node.flowBounds.yPt;
  const pointToCss = composeAffine(
    context.pointToCss ?? scaleAffine(context.scale),
    translationAffine(dxPt, dyPt),
  );
  const frame = canvasPaintFrame(context.ctx, () => {
    context.ctx.translate(dxPt * context.scale, dyPt * context.scale);
    context.ctx.scale(context.scale, context.scale);
  });
  const placedContext: CanvasPaintContext = {
    ...context,
    pointToCss,
    layoutTranslationPt: { xPt: dxPt, yPt: dyPt },
  };
  frame(() => paintParagraphLayout(node, placedContext))();
}

/** A DOCX text-box story's VML shape placed from the page origin
 * (WORD_STORY_VML_PAGE_POSITION). Other producers' page-owned drawings keep
 * their text box's transform and clip. The element index reads the same
 * marker (layout/story-page-anchors.ts). */
function isStoryPagePositionedDrawing(drawing: DrawingLayout): boolean {
  return drawing.anchorLayer?.storyPagePosition === true;
}

function someStoryPagePositionedAnchor(
  blocks: readonly PaintNode[],
  match: (owner: ParagraphLayout, drawing: DrawingLayout) => boolean,
): boolean {
  const visit = (block: PaintNode): boolean => {
    if (block.kind === 'paragraph') {
      return block.drawings.some((drawing) => isStoryPagePositionedDrawing(drawing) && match(block, drawing));
    }
    if (block.kind === 'table') {
      return block.rows.some((row) => row.cells.some((cell) => cell.blocks.some(({ layout }) => visit(layout))));
    }
    return false;
  };
  return blocks.some(visit);
}

/** A text-box story's page-positioned VML drawings with their owning
 * paragraphs, table cells included, in stacking order. */
function storyPagePositionedAnchors(
  blocks: readonly PaintNode[],
): Array<Readonly<{ owner: ParagraphLayout; drawing: DrawingLayout }>> {
  const found: Array<Readonly<{ owner: ParagraphLayout; drawing: DrawingLayout }>> = [];
  someStoryPagePositionedAnchor(blocks, (owner, drawing) => {
    found.push({ owner, drawing });
    return false;
  });
  return found.sort((a, b) => a.drawing.anchorLayer!.relativeHeight - b.drawing.anchorLayer!.relativeHeight
    || a.drawing.anchorLayer!.sourceOrder - b.drawing.anchorLayer!.sourceOrder);
}
