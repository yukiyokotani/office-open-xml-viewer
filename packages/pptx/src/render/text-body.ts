/** Text bodies of shapes and table cells: bullets, autofit, anchoring and line painting. */
import {
  FONT_BASELINE_SENTINEL, FONT_SPACE_SENTINEL,
} from '@silurus/ooxml-core/internal/font-measurement-sentinels';
import { formatAutoNum } from '../autonum-label.js';
import { bulletMarkerFamily } from '../bullet-marker-family.js';
import {
  type ShapeElement, type TextBody, type Paragraph, type BlipBullet, asBullet,
} from '../types';
import {
  usesPathShade, measurePaintBounds, resolveFill as resolveFillCore, EMU_PER_INCH,
  EMU_PER_PT as PT_TO_EMU, peekCachedBitmapByPath, isSymbolFontFamily, hasTextWarp,
  justifiedPiecePositions, drawEaVertRun, MATH_LEADING_EM, shadowBlurDeviation,
} from '@silurus/ooxml-core';
import { segmentsHaveRtl, computeLineVisualOrder, type LineVisualOrder } from '../bidi-line';
import { isSmartArtFallbackShape } from '../smartart-fallback-contrast';
import { resolveTabWidths } from '../tab-layout.js';
import {
  powerPointCompatOffNaturalLine, powerPointExactLinePoints, powerPointNaturalLine,
  type PowerPointFaceMetrics, POWERPOINT_FONT_ALGN_UNIT_PT, powerPointFontAlgnOffset,
  powerPointFontAlgnReference,
} from '../powerpoint-line-metrics.js';
import {
  renderStackedText, type StackedPaintFrame, type StackedParagraphInput,
} from '../stacked-text.js';
import {
  drawingMlLineHeight, drawingMlSpacedLineBox, drawingMlEquationX, drawingMlFirstLine, drawingMlLineX, drawingMlHangingSpace, drawingMlLineShouldJustify,
  drawingMlBlockTop, drawingMlTextRect, justifyLine, type DrawingMlLineSpacing, type Justified,
} from '@silurus/ooxml-core/internal/drawingml-text';
import {
  type RenderContext, type TextRunCallback, emuToPx, hexToRgba, type FetchImage,
} from './context.js';
import { transformedEffectBounds } from './effects.js';
import type { LayoutSegment, LayoutLine } from './text-model.js';
import {
  normalizeFontFamily, buildFont, lineMetricFor, symbolFaceSegments, authoredFamilyOf,
} from './font-stack.js';
import { paintEquation } from './math.js';
import {
  paragraphFirstLine, paragraphHasBullet, lineOverflowsWidth, naturalWidthExceedsBbox,
  codePointCount, hasNativeLetterSpacing, measureTextAdvance, paragraphInputRuns, paragraphTabStops, segmentAdvance,
} from './text-layout.js';
import {
  paintHighlight, paintRunUnderline, paintRunStrike, paintRunDecorations, type GlyphGradientFrame,
  type TextPaint, resolveSegmentTextPaint, paintTransformedGradientText, applyTextRunReflection,
} from './text-paint.js';
import { renderWarpedText } from './warped-text.js';
import { type TableCellText, type CallLayouts, tableParagraphLayout } from './table-layout-memo.js';

/** Authored picture-bullet height before Canvas scale and normAutofit shrink.
 * Shared by preload and text layout so their cache target cannot drift from the
 * marker geometry. ECMA-376 §21.1.2.4.10 absolute size wins over §21.1.2.4.9
 * percentage; with neither, §21.1.2.4.13 inherits the first run/default size. */
export function pictureBulletSizePt(
  body: TextBody,
  para: Paragraph,
  bullet: BlipBullet,
): number {
  let firstRunSizePt: number | null = null;
  for (const run of para.runs) {
    if (run.type === 'text' && run.fontSize != null) {
      firstRunSizePt = run.fontSize;
      break;
    }
  }
  const baseSizePt = firstRunSizePt ?? para.defFontSize ?? body.defaultFontSize ?? 18;
  return bullet.sizePts != null
    ? bullet.sizePts
    : baseSizePt * ((bullet.sizePct ?? 100) / 100);
}
/** LibreOffice editeng `constScaleLevels` (font scale, Y spacing scale). */
const LIBREOFFICE_SHRINK_LEVELS: readonly (readonly [number, number])[] = [
  [1.0, 0.9], [0.925, 0.9], [0.85, 0.9], [0.85, 0.8], [0.775, 0.8], [0.7, 0.8],
  [0.625, 0.8], [0.55, 0.8], [0.475, 0.8], [0.4, 0.8], [0.325, 0.8], [0.25, 0.8],
];

/**
 * The shape-level default text colour passed to {@link renderTextBody} (used
 * by runs whose colour resolves to null). A style-derived `defaultTextColor`
 * (p:style > fontRef) always wins; the synthetic SmartArt fallback shape —
 * which never carries one — takes the slide's contrast-aware default from
 * {@link RenderContext.smartArtFallbackTextColor} so its data-model text is
 * legible on a dark background (issue #805). All other shapes: null (theme
 * default applies downstream).
 */
export function shapeDefaultTextColor(el: ShapeElement, rc: RenderContext): string | null {
  if (el.defaultTextColor) return hexToRgba(el.defaultTextColor);
  if (rc.smartArtFallbackTextColor != null && isSmartArtFallbackShape(el)) {
    return rc.smartArtFallbackTextColor;
  }
  return null;
}

/**
 * True when a paragraph has renderable content — at least one non-empty text
 * run, or any equation run. Line breaks alone (a paragraph the user created by
 * pressing Enter on an empty line) do NOT count as content.
 *
 * PowerPoint does not draw a bullet/number marker on an empty paragraph and
 * does not advance an autoNum counter for it (a blank line between "1." and
 * "2." stays unnumbered and the sequence continues). ECMA-376 §21.1.2.4.x
 * (CT_Bullet / CT_TextCharBullet / CT_TextAutoNumberBullet) gives no numeric
 * rule for this, so PowerPoint's behaviour is the reference: suppress the
 * marker whenever the paragraph carries no real content. This is the plain
 * "is there content?" test, not a sample-specific heuristic.
 */
export function paragraphHasRenderableContent(para: Paragraph): boolean {
  for (const r of para.runs) {
    if (r.type === 'text' && r.text !== '') return true;
    if (r.type === 'math') return true;
  }
  return false;
}

/**
 * Resolve the bullet/number marker *label string* for a paragraph, mutating
 * the per-level autoNum counter map as a side effect. Returns '' (= no marker)
 * for `none`/`inherit` bullets and for empty paragraphs.
 *
 * Empty-paragraph handling (PowerPoint reference behaviour, see
 * `paragraphHasRenderableContent`): when the paragraph has no renderable
 * content we draw no marker AND do not advance the autoNum counter, so a blank
 * line between numbered items keeps the sequence going (… "1." / "" / "2." …).
 *
 * The counter-reset semantics (clear on char bullets / non-list paragraphs)
 * are intentionally kept here so the same map walk the renderer relied on is
 * exercised by the unit tests. Font and colour resolution stay in the renderer
 * because they depend on canvas/theme context.
 */
export function resolveBulletLabel(
  para: Paragraph,
  autoNumCounters: Map<number, number>,
): string {
  const hasContent = paragraphHasRenderableContent(para);
  if (para.bullet.type === 'char') {
    // Reset counters when switching to char bullets.
    autoNumCounters.clear();
    // The authored code; paragraphBullet converts it against the selected
    // face (symbolFaceSegments), which needs the render context.
    return hasContent ? para.bullet.char : '';
  }
  if (para.bullet.type === 'autoNum') {
    if (!hasContent) return '';
    const lvl = para.lvl;
    if (!autoNumCounters.has(lvl)) {
      autoNumCounters.set(lvl, para.bullet.startAt ?? 1);
    } else {
      autoNumCounters.set(lvl, autoNumCounters.get(lvl)! + 1);
    }
    return formatAutoNum(autoNumCounters.get(lvl)!, para.bullet.numType);
  }
  // none / inherit — not a list paragraph; reset autoNum counters.
  autoNumCounters.clear();
  return '';
}

/** Shared marker content, font, color and size resolution (§21.1.2.4).
 * Layout owns placement; the marker's authored properties do not depend on
 * whether its paragraph advances horizontally or down a stacked column. */
function paragraphBullet(body: TextBody, para: Paragraph, paraDefaultColor: string,
  scale: number, fontScale: number, rc: RenderContext, autoNumCounters: Map<number, number>) {
  // Per ECMA-376 §21.1.2.4.13: when no buSz* is declared, the bullet takes
  // the first run's font size. Using paraDefaultFontSizePx here (the layout
  // lvl1pPr defRPr fallback, typically 18pt) oversizes the bullet so a
  // hanging indent calibrated against the run (12pt) can't contain it —
  // that's why the em-dash was overlapping the text.
  const bulletBaseSizePt = (() => {
    for (const r of para.runs) {
      if (r.type === 'text' && r.fontSize != null) return r.fontSize;
    }
    return para.defFontSize ?? body.defaultFontSize ?? 18;
  })();
  const bulletBaseSizePx = bulletBaseSizePt * PT_TO_EMU * scale * fontScale;

  // ECMA-376 §21.1.2.4.4 (CT_TextCharBullet) / §21.1.2.4.10 (buClrTx): when
  // no explicit `<a:buClr>` is present, the bullet inherits the *first run*'s
  // color, NOT the shape-level default text color. The two diverge on
  // templates where `<p:style><a:fontRef>` resolves to white (lt1) — runs
  // override that with their own `<a:rPr><a:solidFill>`, but bullets without
  // a buClr would otherwise pick up the white default and become invisible
  // (the slide-13 sample-2 regression).
  const firstRunColorHex = (() => {
    for (const r of para.runs) {
      if (r.type === 'text' && r.color) return r.color;
    }
    return null;
  })();
  const bulletInheritedColor = firstRunColorHex
    ? hexToRgba(firstRunColorHex)
    : paraDefaultColor;
  // The marker's authored family: its a:buFont, else the text's
  // (bullet-marker-family.ts, shared with font demand and requests).
  const markerSource = bulletMarkerFamily(para);

  let bulletLabel  = '';
  let bulletSizePx = bulletBaseSizePx;
  let bulletFamily = 'sans-serif';
  let bulletFont   = buildFont(false, false, bulletSizePx, bulletFamily, rc);
  let bulletColor  = bulletInheritedColor;
  let bulletFollowsText = false;
  // Picture bullet (`<a:buBlip>`, §21.1.2.4.2). Resolved to its image + drawn
  // size below; stays null for char/number/none bullets.
  let bulletImage: { imagePath: string; mimeType: string; sizePx: number } | null = null;

  // Resolve the marker label and advance the autoNum counter. Empty
  // paragraphs (Enter on a blank line) draw no marker and do not advance the
  // counter — PowerPoint keeps a blank line between numbered items unnumbered
  // while continuing the sequence. ECMA-376 §21.1.2.4.x gives no numeric
  // rule, so PowerPoint's behaviour is the reference (see resolveBulletLabel).
  bulletLabel = resolveBulletLabel(para, autoNumCounters);

  // The parser may emit the picture-bullet variant (`type: "blip"`), which the
  // shared core `Bullet` type doesn't list — narrow once via asBullet.
  const bullet = asBullet(para.bullet);
  if (bullet.type === 'char') {
    const b = bullet;
    // ECMA-376 §21.1.2.4.10 (buSzPts): an ABSOLUTE point size sizes the marker
    // independent of the run — convert pt → px like any run size
    // (PT_TO_EMU·scale·fontScale). It wins over §21.1.2.4.9 (buSzPct, percent of
    // the run size); with neither, the marker takes the run size (§21.1.2.4.13).
    const bSizePx = b.sizePts != null
      ? b.sizePts * PT_TO_EMU * scale * fontScale
      : b.sizePct != null
        ? bulletBaseSizePx * (b.sizePct / 100)
        : bulletBaseSizePx;
    // §21.1.2.4.3 a:buFont names the face of the marker code; without one
    // (buFontTx, §21.1.2.4.7, or no typeface element) the marker follows the
    // text, the first run's font, as an autoNum marker does. A symbol face
    // keeps every code it draws (Wingdings or Symbol where installed); a code
    // it lacks converts to Unicode, drawn in sans-serif: the symbol face's
    // cmap would re-read the converted character as its own code.
    const markerFamily = normalizeFontFamily(markerSource, rc);
    // The marker is one run in one font: where the face draws one of its
    // codes and lacks another (a face with part of its encoding), it stays
    // as authored.
    const keptFont = buildFont(false, false, bSizePx, markerFamily, rc, bulletLabel);
    const segments = bulletLabel && isSymbolFontFamily(authoredFamilyOf(markerFamily, rc))
      ? symbolFaceSegments(bulletLabel, markerFamily, false, false, rc, keptFont) : null;
    const converted = segments?.some((part) => part.mapped) === true
      && ![...bulletLabel].some((code) => rc.symbolFaces?.draws(code, keptFont) === true);
    // (A wholly kept marker takes the judged text too: a kept bare code may
    // be written F0-shifted there.)
    if (segments && (converted || !segments.some((part) => part.mapped))) {
      bulletLabel = segments.map((part) => part.text).join('');
    } else if (segments) {
      // Partly native: as authored, each kept code in its judged form.
      bulletLabel = [...bulletLabel].map((code) => {
        const parts = symbolFaceSegments(code, markerFamily, false, false, rc, keptFont);
        return parts.length === 1 && !parts[0]!.mapped ? parts[0]!.text : code;
      }).join('');
    }
    const convertedFamily = converted ? 'sans-serif' : markerFamily;
    bulletSizePx = bSizePx;
    bulletFamily = convertedFamily;
    bulletFont  = buildFont(false, false, bSizePx, convertedFamily, rc, bulletLabel);
    bulletColor = b.color ? hexToRgba(b.color) : bulletInheritedColor;
    bulletFollowsText = !b.color;
  } else if (bullet.type === 'autoNum') {
    const b = bullet;
    const bSizePx = b.sizePts != null
      ? b.sizePts * PT_TO_EMU * scale * fontScale
      : b.sizePct != null
        ? bulletBaseSizePx * (b.sizePct / 100)
        : bulletBaseSizePx;
    bulletSizePx = bSizePx;
    bulletFamily = normalizeFontFamily(markerSource, rc);
    bulletFont = buildFont(
      false,
      false,
      bSizePx,
      normalizeFontFamily(markerSource, rc),
      rc,
      bulletLabel,
    );
    // ECMA-376 §21.1.2.4.4 (buClr): an explicit `<a:buClr>` colours the
    // auto-number marker, mirroring the char-bullet branch above. Only when it
    // is absent does the marker fall back to the buClrTx default
    // (§21.1.2.4.5 — the inherited first-run colour).
    bulletColor = bullet.color ? hexToRgba(bullet.color) : bulletInheritedColor;
    bulletFollowsText = !bullet.color;
  } else if (bullet.type === 'blip') {
    // ECMA-376 §21.1.2.4.2 picture bullet. Its height follows the text's em
    // box, scaled by `<a:buSzPct>`, while paint preserves the source aspect
    // (§21.1.2.4.9; default 100%). It's not a glyph, so there is no label —
    // an empty paragraph still draws no marker (bulletLabel stays '' and the
    // draw site gates the image on the first line having content).
    // §21.1.2.4.10 (buSzPts): an absolute point size overrides the §21.1.2.4.9
    // percentage, matching the char-bullet branch above.
    const b = bullet;
    const sizePx = pictureBulletSizePt(body, para, b) * PT_TO_EMU * scale * fontScale;
    bulletImage = { imagePath: b.imagePath, mimeType: b.mimeType, sizePx };
  }

  return { bulletLabel, bulletFont, bulletSizePx, bulletFamily, bulletColor, bulletFollowsText, bulletImage };
}

/** The decoded picture of a picture bullet, once it is there. */
function pictureBullet(path: string, rc: RenderContext, fetchImage: FetchImage) {
  return rc.pictureBulletImages?.has(path)
    ? rc.pictureBulletImages.get(path)
    : peekCachedBitmapByPath(path, fetchImage);
}

/** Advance of a paragraph's marker, 0 without one. A picture marker is as wide
 * as its aspect ratio makes it, square until the picture is decoded. */
function markerAdvance(
  ctx: CanvasRenderingContext2D,
  marker: ReturnType<typeof paragraphBullet>,
  rc: RenderContext,
  fetchImage: FetchImage | undefined,
): number {
  if (marker.bulletLabel) {
    ctx.font = marker.bulletFont;
    return ctx.measureText(marker.bulletLabel).width;
  }
  if (!marker.bulletImage) return 0;
  const bitmap = fetchImage && pictureBullet(marker.bulletImage.imagePath, rc, fetchImage);
  return marker.bulletImage.sizePx * (bitmap && bitmap.height > 0 ? bitmap.width / bitmap.height : 1);
}

/**
 * PowerPoint input for stacked vertical text. Paragraph defaults, the stored
 * normAutofit fontScale / lnSpcReduction and paragraph spacing follow the
 * horizontal path; spAutoFit keeps the stored geometry (PowerPoint does not
 * refit an unedited shape). Marker properties share the horizontal resolver;
 * margins and indents are measured in the column reading direction.
 */
function renderStackedTextBody(
  ctx: CanvasRenderingContext2D,
  body: TextBody,
  vert: 'wordArtVert' | 'wordArtVertRtl',
  bx: number,
  by: number,
  bw: number,
  bh: number,
  scale: number,
  bodyDefaultColor: string,
  shapeRotation: number,
  slideNumber: number | undefined,
  rc: RenderContext,
  onTextRun?: TextRunCallback,
  fetchImage?: FetchImage,
): void {
  body = storedAutofitBody(body);
  const pxPerPt = PT_TO_EMU * scale;
  const inner = drawingMlTextRect(bw, bh, { lIns: body.lIns, rIns: body.rIns, tIns: body.tIns, bIns: body.bIns }, scale);
  const bodyDefaultFontSizePx = (body.defaultFontSize ?? 18) * pxPerPt;
  const bodyDefaultBold = body.defaultBold ?? false;
  const bodyDefaultItalic = body.defaultItalic ?? false;
  let sameStyle: ((a: LayoutSegment, b: LayoutSegment) => boolean) | undefined;
  const autoNumCounters = new Map<number, number>();
  const markers: ReturnType<typeof paragraphBullet>[] = [];
  const paragraphs: StackedParagraphInput<LayoutSegment>[] = body.paragraphs.map((para) => {
    const sizePx = para.defFontSize != null ? para.defFontSize * pxPerPt : bodyDefaultFontSizePx;
    const color = para.defColor ? hexToRgba(para.defColor) : bodyDefaultColor;
    const marker = paragraphBullet(body, para, color, scale, 1, rc, autoNumCounters);
    markers.push(marker);
    const built = paragraphInputRuns(para, sizePx, color, scale, bodyDefaultBold, bodyDefaultItalic, 1,
      slideNumber, rc, false, ctx);
    sameStyle ??= built.sameStyle;
    const firstText = built.input.find((item) => item.type === 'text');
    const family = normalizeFontFamily(para.defFontFamily ?? null, rc);
    const bold = para.defBold ?? bodyDefaultBold;
    const italic = para.defItalic ?? bodyDefaultItalic;
    const markStyle: LayoutSegment = firstText?.type === 'text' ? firstText.style : {
      text: '', font: buildFont(bold, italic, sizePx, family, rc, ''), sizePx, color,
      underline: false, strikethrough: false, lineMetric: lineMetricFor(family, bold, italic, rc, ctx), faceFamily: family,
    };
    // §21.1.2.2.2: the insertion position has its own run properties. In
    // particular an explicit noStrike must stop inherited final-mark strokes.
    const endRun = para.endRunProperties;
    const endInput = endRun ? paragraphInputRuns({ ...para, runs: [{ ...endRun, type: 'text', text: ' ' }] },
      sizePx, color, scale, bodyDefaultBold, bodyDefaultItalic, 1, slideNumber, rc, false, ctx)
      .input.find(item => item.type === 'text') : undefined;
    const spacing = (pts: number | null, pct: number | undefined): DrawingMlLineSpacing =>
      pct != null ? { type: 'pct', val: pct }
        : pts != null ? { type: 'pts', val: pts / 100 } : undefined;
    return {
      runs: built.input,
      marginStart: emuToPx(para.marL, scale),
      marginEnd: emuToPx(para.marR, scale),
      firstLineIndent: emuToPx(para.indent, scale),
      marker: !paragraphHasRenderableContent(para) ? undefined : marker.bulletLabel ? {
        text: marker.bulletLabel,
        style: { text: marker.bulletLabel, font: marker.bulletFont, sizePx: marker.bulletSizePx,
          color: marker.bulletColor, underline: false, strikethrough: false,
          gradientFill: marker.bulletFollowsText && firstText?.type === 'text'
            ? firstText.style.gradientFill : undefined,
          faceFamily: marker.bulletFamily, lineMetric: lineMetricFor(marker.bulletFamily, false, false, rc, ctx) },
      } : marker.bulletImage ? {
        advance: marker.bulletImage.sizePx, thickness: marker.bulletImage.sizePx,
      } : undefined,
      alignment: para.alignment,
      lineSpacing: para.spaceLine?.type === 'pts'
        ? { type: 'pts', val: powerPointExactLinePoints(para.spaceLine.val) } : para.spaceLine,
      spaceBefore: spacing(para.spaceBefore, para.spaceBeforePct),
      spaceAfter: spacing(para.spaceAfter, para.spaceAfterPct),
      markStyle,
      endMarkStyle: endInput?.type === 'text' ? endInput.style : undefined,
      eastAsianLineBreak: para.eaLnBrk !== false,
    };
  });
  const hasGradient = paragraphs.some(para => para.runs.some(run => run.style?.gradientFill));
  const columnPaints = new WeakMap<StackedPaintFrame, Map<NonNullable<LayoutSegment['gradientFill']>, TextPaint>>();
  const runs = renderStackedText(ctx, {
    vert,
    rect: { left: bx + inner.left, top: by + inner.top, width: inner.width, height: inner.height },
    anchor: body.verticalAnchor,
    anchorCtr: body.anchorCtr === true,
    wrap: body.wrap !== 'none',
    spcFirstLastPara: body.spcFirstLastPara === true,
    pxPerPt,
    paragraphs,
    sameStyle,
    drawMarker: (index, axisX, top) => {
      const para = body.paragraphs[index];
      if (!paragraphHasRenderableContent(para)) return;
      const marker = markers[index];
      const y = top;
      // §21.1.2.4.2: keep a picture marker per paragraph, sized by the shared
      // buSzPct/buSzPts resolver. Electronic PDF export has shown a single
      // image at the box upper-left for stacked text, but that observation is
      // not isolated across image classes/export paths: no compatibility rule.
      ctx.save();
      const image = marker.bulletImage;
      const bitmap = image ? rc.pictureBulletImages?.has(image.imagePath)
        ? rc.pictureBulletImages.get(image.imagePath) : fetchImage
          ? peekCachedBitmapByPath(image.imagePath, fetchImage) : null : null;
      if (image && bitmap) {
        const h = image.sizePx;
        const w = bitmap.height > 0 ? h * bitmap.width / bitmap.height : h;
        ctx.drawImage(bitmap, axisX - w / 2, y, w, h);
      }
      ctx.restore();
    },
    markerPaint: (index, axisX, baseline) => {
      const marker = markers[index];
      const first = paragraphs[index].runs.find(run => run.type === 'text');
      return marker.bulletFollowsText && first?.type === 'text' && first.style.patternFill && !first.style.gradientFill
        ? resolveSegmentTextPaint(ctx, first.style, axisX, baseline, scale) : marker.bulletColor;
    },
    // Upright and turned glyphs share the same top-to-bottom column frame.
    hasColumnPaint: hasGradient ? style => style.gradientFill !== undefined : undefined,
    paintInColumn: (style, frame, draw) => {
      const fill = style.gradientFill!;
      let paints = columnPaints.get(frame);
      if (!paints) columnPaints.set(frame, paints = new Map());
      let paint = paints.get(fill);
      const toColumn = (target: CanvasRenderingContext2D) => {
        target.translate(frame.right, frame.top);
        target.rotate(Math.PI / 2);
      };
      if (paint === undefined) {
        ctx.save();
        toColumn(ctx);
        paint = resolveSegmentTextPaint(ctx, style, 0, 0, scale, {
          x: 0, y: 0, w: frame.length, h: frame.thickness,
        });
        ctx.restore();
        paints.set(fill, paint);
      }
      paintTransformedGradientText(ctx, draw, paint, toColumn);
    },
    drawUnderline: (style, width, columnSizePx, frame, baselineX, top) => {
      if (!style.underline) return;
      const glyphPaint = frame && style.gradientFill
        ? resolveSegmentTextPaint(ctx, style, 0, 0, scale, {
          x: frame.top - top, y: baselineX - frame.right, w: frame.length, h: frame.thickness,
        })
        : style.color;
      paintRunUnderline(ctx, style, 0, 0, width, glyphPaint, scale, rc.dpr, columnSizePx);
    },
    sameUnderline: (a, b) => a.underline === b.underline && a.underlineStyle === b.underlineStyle
      && a.underlineColor === b.underlineColor && a.underlineFill === b.underlineFill
      && a.underlineLine === b.underlineLine && a.underlineLineNoFill === b.underlineLineNoFill
      && a.color === b.color && a.noFill === b.noFill && a.gradientFill === b.gradientFill,
    drawStrike: (style, x, baseline, width, target) => {
      paintRunStrike(target ?? ctx, style, x, baseline, width, target ? target.fillStyle : style.color, rc.dpr);
    },
    drawObject: (style, x, y) => {
      paintEquation(ctx, style, x, y);
    },
  });
  if (!onTextRun) return;
  for (const run of runs) {
    onTextRun({
      text: run.text, inShapeX: run.x - bx, inShapeY: run.y - by, w: run.w, h: run.h,
      fontSize: run.fontSize, font: run.font, shapeX: bx, shapeY: by, shapeW: bw, shapeH: bh,
      rotation: shapeRotation,
      ...(run.hyperlink ? { hyperlink: run.hyperlink } : {}),
    });
  }
}

/** The ink of one segment in the font Canvas resolved: an equation's box with
 * the leading above it, or the glyphs' actual bounding box (0 where the canvas reports none). */
function segmentInk(seg: LayoutSegment, metrics: TextMetrics | null): { ascent: number; descent: number } {
  if (seg.math) {
    const leading = seg.math.render ? seg.sizePx * MATH_LEADING_EM : 0;
    return { ascent: seg.math.ascent + leading, descent: seg.math.descent };
  }
  return {
    ascent: metrics && metrics.actualBoundingBoxAscent > 0 ? metrics.actualBoundingBoxAscent : 0,
    descent: metrics && metrics.actualBoundingBoxDescent > 0 ? metrics.actualBoundingBoxDescent : 0,
  };
}

/** The ordinary line model's baseline in a line box: 0.8 of the box, moved
 * down far enough that the tallest ink clears the box top, or up so that an
 * equation, whose own box sized the line, does not cross the box bottom.
 * Paint seats every ordinary-model line by it. */
function ordinaryBaselineOffset(lineHeight: number, inkAscent: number, mathDescent: number): number {
  return Math.max(Math.min(lineHeight * 0.8, lineHeight - mathDescent), inkAscent);
}

/** The block height a vertical anchor places: PowerPoint anchors the metric
 * block by its last line's natural descent, not its spaced one (#1610). */
function metricBlockAnchorHeight(
  lines: readonly { lineHeight: number; metricAscent?: number; metricNaturalDescent?: number }[],
  requiredHeight: number,
): number {
  const last = lines[lines.length - 1];
  return last?.metricAscent !== undefined && last.metricNaturalDescent !== undefined
    ? requiredHeight - (last.lineHeight - last.metricAscent) + last.metricNaturalDescent
    : requiredHeight;
}

/** A segment's baseline displacement in paint: the run's a:rPr@baseline
 * (thousandths of a percent of its size; positive raises a superscript). */
function segmentBaselineShift(seg: LayoutSegment): number {
  return seg.baseline ? -(seg.baseline / 100000) * seg.sizePx : 0;
}

/**
 * A body with its stored `a:normAutofit` (ECMA-376 §21.1.2.1.3) applied to the
 * authored sizes; the same object when nothing is stored. As PowerPoint's PDF
 * exports show:
 * - a scaled size is a whole number of points (24 pt at 92.5 % is 22 pt);
 * - `lnSpcReduction` is taken off the line-spacing percentage (90 % less 20 %
 *   is 70 %); exact `spcPts` lines keep their height, as the spec says;
 * - `spcPts` paragraph spacing is not scaled.
 */
function storedAutofitBody(body: TextBody): TextBody {
  if (body.autoFit !== 'norm') return body;
  const scale = body.fontScale != null && body.fontScale > 0 && body.fontScale < 1 ? body.fontScale : 1;
  const reduction = body.lnSpcReduction ?? 0;
  if (scale === 1 && reduction === 0) return body;
  const size = <T extends number | null | undefined>(points: T): T => (
    points == null || scale === 1 ? points : Math.max(1, Math.round(points * scale)) as T);
  const sized = <T extends { fontSize?: number | null }>(run: T): T => ({ ...run, fontSize: size(run.fontSize) });
  return {
    ...body,
    autoFit: 'none',
    defaultFontSize: size(body.defaultFontSize ?? 18),
    paragraphs: body.paragraphs.map((para) => {
      const { spaceLine, bullet } = para;
      return {
        ...para,
        defFontSize: size(para.defFontSize),
        spaceLine: reduction === 0 || spaceLine?.type === 'pts' ? spaceLine
          : { type: 'pct', val: Math.max(0, (spaceLine?.val ?? 100000) - reduction * 100000) },
        bullet: 'sizePts' in bullet ? { ...bullet, sizePts: size(bullet.sizePts) } : bullet,
        runs: para.runs.map(sized),
        endRunProperties: para.endRunProperties && sized(para.endRunProperties),
      };
    }),
  };
}

// Exported (like `layoutParagraph` / `paintHighlight`) so the picture-bullet
// draw path can be unit-tested against a mock 2D context without standing up a
// full canvas. Not re-exported from index.ts — module-internal otherwise.
export function renderTextBody(
  ctx: CanvasRenderingContext2D,
  body: TextBody,
  bx: number,
  by: number,
  bw: number,
  bh: number,
  scale: number,
  shapeDefaultTextColor: string | null = null,
  shapeRotation = 0,
  shapeFlipH = false,
  shapeFlipV = false,
  themeDefaultColor = '#000000',
  slideNumber?: number,
  rc: RenderContext = { themeMajorFont: null, themeMinorFont: null, dpr: 1 },
  onTextRun?: TextRunCallback,
  measureOnly = false,
  fetchImage?: FetchImage,
  // ECMA-376 §20.1.10.83 `eaVert` ("East Asian Vertical"): CJK glyphs stand
  // UPRIGHT while Latin rotates. Set true ONLY when re-entering horizontally
  // inside the +90°-rotated `eaVert` frame (below), so the run-draw loop applies
  // per-glyph UAX#50 orientation via `drawEaVertRun`. False for `horz` and for
  // `vert`/`vert270` (whose spec meaning IS to rotate every glyph), keeping those
  // paths byte-identical. `tableCell` also sets digits upright (layoutParagraph).
  eaVertUpright: boolean | 'tableCell' = false,
  // Table rows measure with the painted line box (when lnSpc is omitted,
  // 1.2 × size per line, or the natural box of an explicit
  // compatLnSpc="0"). Only cells that keep renderTable's earlier rule pass
  // false for a positive row and, without spAutoFit, measure an
  // omitted-lnSpc line by its glyph size.
  measureNaturalLineSpacing = measureOnly,
  // renderTable's per-cell inputs (TableCellText). Only the cell's own flat
  // layout uses them: rotated, stacked and warped re-entries, and any other
  // renderTextBody call, lay out afresh.
  tableCell?: TableCellText,
  // ECMA-376 §20.1.10.83 `mongolianVert`: set only by the rotated re-entry
  // below. Each line box is placed at its reflection across the inset
  // rectangle, so the lines of the +90° frame advance left to right.
  linesReflected = false,
): number | void {
  // Layouts of this call at its current font scale: a body laid out again
  // at that scale (the ordinary model after the metric one) breaks each
  // paragraph once. Lines are never modified after layout (see
  // tableParagraphLayout), so reuse paints what a fresh layout would.
  const callLayouts: CallLayouts = { fontScale: undefined, byParagraph: new Map() };
  // A growth-rule table cell is sized and painted by the painted line box.
  // spAutoFit's allowance for the resolved font's design box (#1473) is
  // shape autofit: it resizes a shape, and the host font's bounding box is
  // not the line advance (PowerPoint for Mac control7: table cells with and
  // without spAutoFit, Arial and Cambria Math, keep identical rows and
  // baselines), so it stays out of table cells on the growth rule,
  // in measurement and in paint alike (baseline and vertical anchor), so the
  // row sizing and the glyph placement use one geometry.
  const paintedLineBox = tableCell?.paintedLineBox === true;
  // Stacked vertical text (wordArtVert / wordArtVertRtl): upright glyphs one
  // above another in columns; see stacked-text.ts and core layoutStackedText.
  if (body.vert === 'wordArtVert' || body.vert === 'wordArtVertRtl') {
    // Like the rotated modes, a table row measures a vertical body by its box.
    if (measureOnly) return bw;
    renderStackedTextBody(ctx, body, body.vert, bx, by, bw, bh, scale, shapeDefaultTextColor ?? themeDefaultColor,
      shapeRotation, slideNumber, rc, onTextRun, fetchImage);
    return;
  }

  // Vertical text: rotate rendering context so text flows top-to-bottom.
  // "vert", "eaVert" and "mongolianVert" turn 90° clockwise; "vert270"
  // turns 270° (= 90° counterclockwise). `mongolianVert` (§20.1.10.83) is
  // eaVert's glyph orientation with the lines advancing left to right:
  // PowerPoint places `v1` at the left and `v2` to its right with anchor t
  // against the left inset, where eaVert starts at the right (tests/corpus
  // pptx-021 slide 7, cells V3 and V6, Windows and Mac PDFs). In the turned
  // frame that is each line box reflected across the inset rectangle.
  const isVert    = body.vert === 'vert' || body.vert === 'eaVert' || body.vert === 'mongolianVert';
  const isVert270 = body.vert === 'vert270';

  if (isVert || isVert270) {
    // Set up a rotated coordinate space:
    // Centre of the bounding box remains fixed; swap w and h for the text layout.
    const cx = bx + bw / 2;
    const cy = by + bh / 2;
    const vertRot = isVert ? 90 : -90;

    // Wrap onTextRun to convert from the rotated sub-frame back to the original
    // shape frame so that _buildTextLayer can apply a single CSS rotation.
    //
    // In the recursive call the origin is (-bh/2, -bw/2) with axes (bh, bw).
    // For a run at canvas (penX, cursorY) in that sub-frame:
    //   inShapeX_rec = penX + bh/2,  inShapeY_rec = cursorY + bw/2
    //
    // We need the position in the *original* shape frame so that after
    // CSS rotate(shapeRotation + vertRot) the span lands on the same pixel:
    //   inShapeX_span = penX + bw/2 = inShapeX_rec - bh/2 + bw/2
    //   inShapeY_span = cursorY + bh/2 = inShapeY_rec - bw/2 + bh/2
    const wrappedOnTextRun: TextRunCallback | undefined = onTextRun
      ? (run) => onTextRun({
          ...run,
          inShapeX: run.inShapeX - bh / 2 + bw / 2,
          inShapeY: run.inShapeY - bw / 2 + bh / 2,
          shapeX: bx,
          shapeY: by,
          shapeW: bw,
          shapeH: bh,
          rotation: shapeRotation,
          textBodyRotation: vertRot,
        })
      : undefined;

    if (measureOnly) {
      // The rotated sub-frame's content height runs along the original width
      // axis; for a table row the vertical extent is the original box width.
      return bw;
    }
    ctx.save();
    ctx.translate(cx, cy);
    ctx.rotate(isVert270 ? -Math.PI / 2 : Math.PI / 2);
    // After rotation the "width" direction of the new frame is the original height.
    // `eaVert` and `mongolianVert` re-enter with per-glyph uprighting (UAX#50):
    // CJK stands up, Latin stays sideways. `vert`/`vert270` re-enter WITHOUT
    // it — their spec meaning is to rotate every glyph — so those stay
    // byte-identical to before.
    const mongolian = body.vert === 'mongolianVert';
    // The insets belong to the sides of the shape, not of the text: a line
    // starts at tIns when turned clockwise and at bIns when turned the other
    // way (PowerPoint PDF exports of vert270 and eaVert bodies; Word's
    // controls agree, see docx compatibility.ts).
    const { lIns, tIns, rIns, bIns } = body;
    const turned = isVert270
      ? { lIns: bIns, tIns: lIns, rIns: tIns, bIns: rIns }
      : { lIns: tIns, tIns: rIns, rIns: bIns, bIns: lIns };
    renderTextBody(ctx, { ...body, ...turned, vert: 'horz' }, -bh / 2, -bw / 2, bh, bw, scale, shapeDefaultTextColor, 0, false, false, themeDefaultColor, slideNumber, rc, wrappedOnTextRun, false, fetchImage,
      (body.vert === 'eaVert' || mongolian) && (rc.tableRowHeightRule !== 'fixedUnlessSlack' && tableCell ? 'tableCell' : true), false, undefined, mongolian);
    ctx.restore();
    return;
  }

  // ── WordArt text warp (ECMA-376 §20.1.9.19, prstTxWarp) ──────────────────
  // When the body carries a known warp preset, each glyph is mapped through the
  // preset's envelope rather than laid out flat. This is a *separate* draw path
  // gated on the warp's presence, so every unwarped body renders exactly as
  // before (byte-identical). measureOnly bodies fall through to the flat pass —
  // a warped shape is fixed-size, not a table cell auto-sizing to its text.
  const warp = body.textWarp;
  if (!measureOnly && warp && hasTextWarp(warp.preset)) {
    renderWarpedText(
      ctx,
      body,
      warp.preset,
      warp.adj ?? [],
      bx,
      by,
      bw,
      bh,
      scale,
      shapeDefaultTextColor ?? themeDefaultColor,
      rc,
    );
    return;
  }

  const authored = body;
  body = storedAutofitBody(authored);
  // Shared table layouts are keyed by the authored paragraphs.
  const tableLayouts = body === authored ? tableCell?.layouts : undefined;
  const textRect = drawingMlTextRect(bw, bh, {
    lIns: body.lIns, rIns: body.rIns, tIns: body.tIns, bIns: body.bIns,
  }, scale);
  let lPad = emuToPx(body.lIns, scale);
  let rPad = emuToPx(body.rIns, scale);
  let tPad = emuToPx(body.tIns, scale);
  let bPad = emuToPx(body.bIns, scale);
  // Insets that together exceed the box (drawingMlTextRect). Table cells are
  // not measured.
  if (!tableCell && !measureOnly) {
    if (lPad + rPad > bw) { lPad = textRect.left; rPad = bw - lPad; }
    if (bh > 0 && tPad + bPad > bh) { tPad = textRect.top; bPad = bh - tPad; }
  }
  // ECMA-376 §20.1.10.5 spAutoFit: "the shape's height and width should resize
  // to accommodate the text". The bbox is no longer a wrap boundary in that
  // mode — the shape grows to fit. Treating spAutoFit as wrap=none on the
  // horizontal axis keeps mixed-size sequences (e.g. "20代", "YoY+11.9%")
  // on one line, matching PowerPoint. Vertical growth is handled below by
  // the spAutoFit branch in the height calculation.
  // ECMA-376 §20.1.10.5 spAutoFit + §20.1.10.7 wrap interaction:
  // - `wrap="none"`: text never wraps (regardless of autoFit).
  // - `wrap="square"` + `<a:spAutoFit/>`: PowerPoint auto-fits the SHAPE to
  //   the text. If the text's natural single-line width fits the bbox, the
  //   shape stays at its current width and the text doesn't wrap (sample-2
  //   slide-13's "20代" textbox: ~50px text in ~70px bbox → no wrap). If
  //   the natural width exceeds the bbox, text wraps and the shape grows
  //   vertically (sample-2 slide-16's "1Q業績 要因" callouts: a single
  //   long Japanese paragraph that has to wrap within a fixed-width bbox).
  // - `wrap="square"` (default) without spAutoFit: always wrap.
  //
  // The pre-pass below measures the paragraphs' total natural width; if
  // every paragraph fits the bbox without wrapping, we keep the spAutoFit
  // "no-wrap" semantics. Otherwise we wrap normally so the long text
  // doesn't run off the side of the shape.
  const baseDoWrap = body.wrap !== 'none';
  const isSpAutoFit = body.autoFit === 'sp';
  // A growth-rule table cell keeps its authored wrap policy: spAutoFit cells
  // lay out like plain cells in PowerPoint table cells (PowerPoint for Mac
  // control7, see useResolvedFontMetrics below), so the shape autofit
  // no-wrap shortcut is not applied there, in sizing or paint.
  // The application whose table rows follow their own rule also counts the
  // spaces before a line break in the line (its PDFs of centred and
  // right-aligned paragraphs), unlike those at a wrap.
  const sourceLineEnds = rc.tableRowHeightRule === 'fixedUnlessSlack';
  const naturalCounters = new Map<number, number>();
  const doWrap = isSpAutoFit && !paintedLineBox
    ? (baseDoWrap && naturalWidthExceedsBbox(ctx, body, bw, lPad, rPad, scale, rc, slideNumber,
      (para) => markerAdvance(ctx, paragraphBullet(body, para, '', scale, 1, rc, naturalCounters), rc, fetchImage)))
    : baseDoWrap;
  // ECMA-376 §20.1.10.34 numCol — distribute paragraphs across N text columns.
  const numCol = Math.max(1, body.numCol ?? 1);
  const spcColPx = emuToPx(body.spcCol ?? 0, scale);

  const bodyDefaultBold   = body.defaultBold   ?? false;
  const bodyDefaultItalic = body.defaultItalic ?? false;
  const bodyDefaultColor = shapeDefaultTextColor ?? themeDefaultColor;

  // ── Pass 1: lay out all paragraphs ──────────────────────────────────────

  interface LineEntry {
    line: LayoutLine;
    linePx: number;       // spacing advancement (lineHeight + spaceAfter for last line)
    lineHeight: number;   // pure line height used for baseline positioning (without spaceAfter)
    naturalLineHeight: number;
    metricNaturalAscent?: number;
    baselineLineHeight: number; // authored box used only to seat this line's glyph baseline
    topGapPx: number;     // spaceBefore for first line of paragraph
    textXOffset: number;  // additional X offset for first-line indent (non-bullet)
    bulletLabel: string;  // text to render as bullet ('' = none)
    bulletFont: string;
    bulletColor: string;
    bulletFollowsText: boolean;
    markerPx: number;     // marker start from the leading text edge
    markerWidth: number;
    // Picture bullet (`<a:buBlip>`, §21.1.2.4.2): the resolved image + its
    // authored height in px (scaled by buSzPct); painting preserves the source
    // aspect ratio. null when this paragraph has no picture bullet. Only set on
    // the paragraph's first line.
    bulletImage: { imagePath: string; mimeType: string; sizePx: number } | null;
    textX: number;        // canvas X for text
    textMaxW: number;     // max wrap width
    alignment: string;
    isLastLine: boolean;
    para: Paragraph;
    /** This spAutoFit line replaces an authored-font design floor with metrics
     * from the font Canvas actually resolved. */
    useResolvedFontMetrics: boolean;
    /** PowerPoint's metric ascent of the spaced line (px), when every run of
     * the body has a known face; undefined for the ordinary 0.8 × line model. */
    metricAscent?: number;
    /** The line's natural (unspaced) descent in the metric model. */
    metricNaturalDescent?: number;
  }

  // buildLayout runs Pass 1 at a given font scale (1.0 = normal; <1 = shrink to fit)
  // `spacingScale` (model sources with shrinkOnOverflow): LibreOffice's
  // spacing factor, which scales proportional/single line heights and
  // paragraph spacing. A stored PowerPoint scale is already in the sizes
  // (storedAutofitBody).
  const buildLayout = (fontScale: number, metric: boolean, spacingScale?: number): {
    allLines: LineEntry[];
    totalHeight: number;
    requiredHeight: number;
    metricOk: boolean;
  } => {
  const bodyDefaultFontSizePx = (body.defaultFontSize ?? 18) * PT_TO_EMU * scale * fontScale;
  const lineSpacingReduction = 1 - (spacingScale ?? 1);
  const allLines: LineEntry[] = [];
  let totalHeight = 0;
  // Visual bounds may be taller than the baseline advance. This is especially
  // important for spAutoFit: the live Canvas font box must enlarge the SHAPE
  // enough to contain the last line, but must not silently become the pitch of
  // every preceding line when a:lnSpc is omitted (#1473).
  let requiredHeight = 0;
  // Every line must resolve PowerPoint's metric split (see
  // powerpoint-line-metrics.ts) for the body to use it; one body never mixes
  // the two line models.
  let metricOk = metric;

  // AutoNum counters per list level
  const autoNumCounters = new Map<number, number>();

  for (let paraIdx = 0; paraIdx < body.paragraphs.length; paraIdx++) {
    const para = body.paragraphs[paraIdx];
    const marLPx   = emuToPx(para.marL,   scale);
    const marRPx   = emuToPx(para.marR,   scale);

    // Para-level defaults (cascade: para defRPr → body default)
    const paraDefaultFontSizePx = para.defFontSize != null
      ? para.defFontSize * PT_TO_EMU * scale * fontScale : bodyDefaultFontSizePx;
    const paraDefaultColor = para.defColor
      ? hexToRgba(para.defColor) : bodyDefaultColor;

    const marker = paragraphBullet(body, para, paraDefaultColor, scale, fontScale, rc, autoNumCounters);
    const { bulletLabel, bulletFont, bulletColor, bulletFollowsText, bulletImage } = marker;
    const markerWidth = markerAdvance(ctx, marker, rc, fetchImage);
    // Text start of the first line (marker, hanging gutter, positive indent);
    // continuation lines start at marL.
    const { markerPx, indentPx: firstLineIndentPx } = paragraphFirstLine(para, markerWidth, scale);

    // Text start X and wrap width.
    //
    // ECMA-376 §20.1.10.34 numCol — the bbox is split into N equal columns
    // separated by `spcCol` gutters, and paragraphs flow column-by-column.
    // For Pass 1 we lay out at the column width so wrapping & line counts are
    // correct; Pass 2 reuses the same lines and just shifts the X origin per
    // column. textX below is relative to column 0; the column shift
    // is added later when we walk `allLines`.
    const colWidth = numCol > 1
      ? (bw - lPad - rPad - (numCol - 1) * spcColPx) / numCol
      : bw - lPad - rPad;
    // marL is the leading margin: the right one of an rtl paragraph.
    const textX    = bx + lPad + (para.rtl ? marRPx : marLPx);
    const textMaxW = colWidth - marLPx - marRPx;

    const maxW = doWrap ? textMaxW : Infinity;
    // A signed first-line indent changes ONLY the first line's wrap budget
    // (continuation lines keep the full width), in lockstep with the draw-side
    // `textXOffset` (§below) and the naturalWidthExceedsBbox measurement.
    const lines = tableParagraphLayout(tableLayouts, callLayouts, ctx, para, maxW, paraDefaultFontSizePx, paraDefaultColor, scale, marLPx, bodyDefaultBold, bodyDefaultItalic, fontScale, slideNumber, rc, firstLineIndentPx,
      !sourceLineEnds && body.wrap === 'none' && para.alignment !== 'l', eaVertUpright === 'tableCell');

    // spaceBefore/After are in hundredths of a point → convert to canvas px.
    // Percentage forms (ECMA-376 §21.1.2.3.11 spcPct) are resolved per line
    // below, against the text size of the line the spacing is attached to.
    const paraSpacingScale = spacingScale ?? fontScale;
    const spaceBeforePx = para.spaceBefore != null ? (para.spaceBefore / 100) * PT_TO_EMU * scale * paraSpacingScale : 0;
    const spaceAfterPx  = para.spaceAfter  != null ? (para.spaceAfter  / 100) * PT_TO_EMU * scale * paraSpacingScale : 0;

    let equationGroup: { first: number; start: number; width: number } | undefined;
    for (let i = 0; i < lines.length; i++) {
      // Not const: fontAlgn below gives this pass its own copy of the line.
      let line = lines[i];
      const isFirst = i === 0;
      const isLast  = i === lines.length - 1;

      // Line height: use the max font size among rendered segments. The layout
      // default (paraDefaultFontSizePx) is used only as a fallback for empty
      // paragraphs — otherwise PowerPoint slide-layouts with placeholder
      // defaults like `defRPr sz="30000"` (300pt prompt-text marker) would
      // inflate lineHeight and push real 24pt runs far below the anchor.
      let maxSizePx = 0;
      const metricRuns: { sizePx: number; face: PowerPointFaceMetrics }[] = [];
      const equations = { sizePx: 0, ascent: 0, descent: 0 };
      // Measure the fonts Canvas actually resolved (including browser
      // substitutions). A tall live font box is retained for containment under
      // spAutoFit, but PowerPoint does not repeat that box as the implicit
      // baseline pitch when `<a:lnSpc>` is omitted.
      let resolvedFontLine = 0;
      for (const seg of line.segments) {
        // For an equation, the line must be at least as tall as its own font
        // size (so a short label like "y"/"p"/"z" gets the normal font-ascent
        // baseline and sits where PowerPoint puts it — not floated up by its
        // tight ink box), AND tall enough for its visual box (fractions, norms,
        // big operators) to fit inside the 1.2× leading.
        const effSize = seg.math
          ? Math.max(seg.sizePx, (segmentInk(seg, null).ascent + seg.math.descent) / 1.2)
          : seg.sizePx;
        if (effSize > maxSizePx) maxSizePx = effSize;
        if (seg.math) {
          const ink = segmentInk(seg, null);
          equations.sizePx = Math.max(equations.sizePx, seg.sizePx);
          equations.ascent = Math.max(equations.ascent, ink.ascent);
          equations.descent = Math.max(equations.descent, ink.descent);
          // Its place under fontAlgn is not measured.
          if (para.fontAlgn) metricOk = false;
        }
        else if (!seg.isTab) {
          if (seg.lineMetric === undefined) metricOk = false;
          else metricRuns.push({ sizePx: seg.sizePx, face: seg.lineMetric });
          // A run's latin face sizes its line even where an East Asian or
          // symbol segment draws no latin glyph; an unused ea or cs face does
          // not (#1610 supplements 2 and 3).
          if (seg.lineMetricLatin === null) metricOk = false;
          else if (seg.lineMetricLatin !== undefined
            && seg.lineMetricLatin !== seg.lineMetric) {
            metricRuns.push({ sizePx: seg.sizePx, face: seg.lineMetricLatin });
          }
        }
        if (!seg.math) {
          if (isSpAutoFit) {
            ctx.font = seg.font;
            const metrics = ctx.measureText(seg.text || FONT_BASELINE_SENTINEL);
            const fontAscent = metrics.fontBoundingBoxAscent ?? 0;
            const fontDescent = metrics.fontBoundingBoxDescent ?? 0;
            const resolved = fontAscent + fontDescent;
            if (resolved > resolvedFontLine) resolvedFontLine = resolved;
          }
        }
      }
      // Break / end-of-paragraph marks after text: their face at the size of
      // the run they follow (layoutParagraph `followingMark`). A mark whose
      // face has no reference metrics (a generic or embedded family) draws
      // nothing, so it is left out rather than taking the whole body off the
      // metric model.
      for (const mark of line.metricMarks ?? []) {
        if (mark.lineMetric !== undefined) metricRuns.push({ sizePx: mark.sizePx, face: mark.lineMetric });
      }
      // An equation claims the line of text of its size (PowerPoint's PDF of 12
      // and 32 pt in either order). A mark after it gives that line already;
      // before text it takes the text's face, for PowerPoint takes the box of
      // the math font, which the host may not have.
      const largestRun = metricRuns.reduce<typeof metricRuns[number] | undefined>(
        (largest, run) => (largest && largest.sizePx >= run.sizePx ? largest : run), undefined);
      if (largestRun && equations.sizePx > largestRun.sizePx) {
        metricRuns.push({ sizePx: equations.sizePx, face: largestRun.face });
      }
      if (maxSizePx === 0) maxSizePx = paraDefaultFontSizePx;
      const textMaxSizePx = maxSizePx;
      // Bullet font size also counts, except in a growth-rule table cell: a
      // PowerPoint for Mac control (1 x 3, 24pt rows, zero margins, 20pt
      // Arial "Hg", hanging indent) keeps rows 24/24/24 and the text
      // baseline at 18.96pt with no bullet, "•" at 100/200/300%, "1." at
      // 200% and a Cambria Math "•" at 200%, the marker ink overflowing
      // above the row (-9.49pt at 300%). The line is sized and seated by its
      // text runs only there (control8, 2026-11-29).
      if (isFirst && bulletLabel && !paintedLineBox) {
        ctx.font = bulletFont;
        const bm = ctx.measureText(FONT_BASELINE_SENTINEL);
        const bSizeApprox = bm.actualBoundingBoxAscent + bm.actualBoundingBoxDescent;
        if (bSizeApprox > maxSizePx) maxSizePx = bSizeApprox;
      }
      // A picture bullet's box also counts toward the line height so a tall
      // bitmap marker isn't clipped by a short first line.
      if (isFirst && bulletImage && bulletImage.sizePx > maxSizePx) {
        maxSizePx = bulletImage.sizePx;
      }
      // A marker taller than the text is outside the #1610 controls.
      if (maxSizePx > textMaxSizePx) metricOk = false;

      // PowerPoint's natural single-line pitch is 120% of the authored text size.
      // An Office-produced boundary deck confirms that this is independent of
      // the chosen font and of spAutoFit: Meiryo and Arial, fixed and spAutoFit
      // shapes all keep the same omitted-lnSpc pitch at a given point size.
      // Percentage spacing scales this renderer's PowerPoint-compatible natural
      // line box (ECMA-376 §21.1.2.2.5/.11 defines the authored percentage;
      // Office output supplies the line-box compatibility behaviour).
      // PowerPoint grows a positive a:tr@h to its content (observed). A
      // PowerPoint table control with 16pt text,
      // 120% lnSpc and 8.5pt vertical cell margins grows a 36.85pt row;
      // changing only lnSpc to 100% or the margins to zero does not. Explicit
      // percentage spacing therefore consumes the painted natural line box
      // even for one final line. Omitted lnSpc does too: PowerPoint PDF
      // controls (Windows and Mac) with zero cell margins grow 12, 20 and
      // 22pt minima holding one 20pt line to 24pt, 44 and 30pt minima holding
      // two to 48pt, a 6pt minimum holding one 10pt line to 12pt, and add
      // 3.6pt marT/marB on top (31.2pt). Neither path uses a substituted
      // font's design box.
      const naturalSingle = maxSizePx * 1.2;
      // A growth-rule cell drops spAutoFit's design-box allowance for lines of
      // glyph runs. PowerPoint for Mac control7 pairs table cells with and
      // without <a:spAutoFit/>: two Arial 20pt lines at exact 16pt (rows
      // 24/32.55/24, baselines 12.00 and 28.08), 20pt Cambria Math "Hg" with
      // its tall design box and 20pt Arial "Hg" (both 24/24/24, baseline
      // 18.96) are identical, so in a table cell spAutoFit changes neither
      // the row height nor the baseline, and a tall design box does not move
      // the baseline.
      const useResolvedFontMetrics = isSpAutoFit && !paintedLineBox
        && resolvedFontLine > naturalSingle;
      // A live resolved font box describes containment, not baseline advance.
      // Keeping the two values separate prevents a tall Meiryo design box from
      // being repeated between every pair of lines under spAutoFit (#1473).
      const implicitSingle = naturalSingle;
      // Paint and table measurement agree on the line box. The glyph-box
      // measure below is kept only for rows that keep renderTable's earlier
      // rule (measureNaturalLineSpacing false).
      const paintedLineHeight = drawingMlLineHeight(
        implicitSingle, para.spaceLine, PT_TO_EMU * scale,
      );
      let lineHeight = paintedLineHeight;
      if (measureOnly && !isSpAutoFit && !measureNaturalLineSpacing) {
        if (!para.spaceLine) {
          lineHeight = maxSizePx;
        }
      }
      // PowerPoint retains its established percentage-line advance, but seats
      // glyphs from a tall resolved fallback inside the authored percentage
      // box. Keeping that box separate from `lineHeight` fixes the first-line
      // origin without tightening every continuation line in the paragraph.
      const baselineLineHeight = para.spaceLine?.type === 'pct'
        ? maxSizePx * (para.spaceLine.val / 100000)
        : lineHeight;
      // LibreOffice's spacing factor (editeng CreateLines) scales single and
      // proportional lines alike: its ODF import reads a 100% line height as
      // single spacing (the Off rule), which the factor scales too.
      if (lineSpacingReduction !== 0 && para.spaceLine?.type !== 'pts') {
        lineHeight *= 1 - lineSpacingReduction;
      }
      // PowerPoint's metric line (#1610, powerpoint-line-metrics.ts): the
      // same 1.2 × size box, split at the baseline by the runs' faces and
      // re-divided for lnSpc by the shared DrawingML rule. An empty line (no
      // glyphs) takes a 0.8 split; its split moves no visible glyph and the
      // next line's top depends only on the line height. spcPts is rounded to
      // whole points first.
      let metricAscent: number | undefined;
      let metricNaturalDescent: number | undefined;
      let metricNaturalAscent: number | undefined;
      // A percentage spcBef/spcAft is a fraction of one natural line: 1.2 ×
      // size in the #1610 model, the natural box under compatLnSpc="0".
      let pctSpacingUnit = naturalSingle;
      // An explicit compatLnSpc="0" selects the #1604 natural box
      // (powerPointCompatOffNaturalLine). Its face participation is the
      // #1610 one (the run's own face and its latin face). A line with no
      // glyph run has no measured box in that model, and neither has a face
      // without Excel tables; either keeps the ordinary model for the body.
      const compatOff = body.compatLnSpc === false;
      if (metric && metricOk && compatOff
        && (metricRuns.length === 0 || metricRuns.some((r) => r.face.excel === undefined))) {
        metricOk = false;
      }
      // pPr@fontAlgn t / ctr / b (powerPointFontAlgnReference): the line box
      // is split at its alignment reference and each glyph run is offset from
      // it. A line without runs has nothing to align and keeps the baseline
      // rule.
      const fontAlgn = para.fontAlgn;
      let alignedLine: { ascent: number; descent: number } | undefined;
      if (metric && metricOk && fontAlgn && metricRuns.length > 0) {
        const unitPx = POWERPOINT_FONT_ALGN_UNIT_PT * PT_TO_EMU * scale;
        alignedLine = powerPointFontAlgnReference(fontAlgn, metricRuns, compatOff, unitPx);
        if (!alignedLine) metricOk = false;
        // The offsets belong to this metric pass only. They go on a copy of
        // the line, never on the laid-out segments: a pass the body discards
        // (metricOk false later) must not leave them on lines that the
        // ordinary-model pass, or a table's measured-layout reuse
        // (tableParagraphLayout), paints again.
        const offsets: number[] = [];
        for (const seg of line.segments) {
          if (!alignedLine) break;
          if (seg.isTab || !seg.text) {
            offsets.push(NaN);
            continue;
          }
          const offset = seg.lineMetric
            && powerPointFontAlgnOffset(fontAlgn, { sizePx: seg.sizePx, face: seg.lineMetric }, compatOff, unitPx);
          if (offset === undefined) {
            metricOk = false;
            break;
          }
          offsets.push(offset);
        }
        if (metricOk) {
          line = {
            ...line,
            segments: line.segments.map((seg, k) =>
              Number.isNaN(offsets[k]) ? seg : { ...seg, fontAlgnOffsetPx: offsets[k] }),
          };
        }
      }
      if (metric && metricOk && !(measureOnly && !isSpAutoFit && !measureNaturalLineSpacing && !para.spaceLine)) {
        const emptyLinePx = equations.sizePx > 0 ? equations.sizePx * 1.2 : naturalSingle;
        const textLine = alignedLine ?? (compatOff
          ? powerPointCompatOffNaturalLine(metricRuns.map((r) => ({ sizePx: r.sizePx, box: r.face.excel! })))
          : metricRuns.length > 0
            ? powerPointNaturalLine(metricRuns.map((r) => ({ sizePx: r.sizePx, share: r.face.share })))
            : { ascent: emptyLinePx * 0.8, descent: emptyLinePx * 0.2 });
        // An equation keeps the line of the text beside it and extends it only
        // where its own box is taller (PowerPoint's PDFs: the lines of a box
        // with equations stand as in one without).
        const natural = {
          ascent: Math.max(textLine.ascent, equations.ascent),
          descent: Math.max(textLine.descent, equations.descent),
        };
        if (compatOff) pctSpacingUnit = natural.ascent + natural.descent;
        const spacing = para.spaceLine?.type === 'pts'
          ? { type: 'pts' as const, val: powerPointExactLinePoints(para.spaceLine.val) }
          : para.spaceLine;
        const box = drawingMlSpacedLineBox(natural, spacing, PT_TO_EMU * scale,
          lineSpacingReduction);
        lineHeight = box.ascent + box.descent;
        metricAscent = box.ascent;
        metricNaturalDescent = natural.descent;
        metricNaturalAscent = natural.ascent;
      }
      // ECMA-376 §21.1.2.2.9-.10 with §21.1.2.3.11: a percentage spcBef /
      // spcAft is a fraction of the text size, 100000 being one line. It is
      // taken from the first line for space before and from the last line for
      // space after. PowerPoint's unit is one single line of that text: its
      // largest size × 1.2. It does not depend on the paragraph's lnSpc,
      // lnSpcReduction, or a substituted font's design line. This comes from
      // PowerPoint's PDF of a spacing control deck: 100% before and after
      // 40 pt Arial or Meiryo adds 48 pt with lnSpc 100% and with lnSpc 80%.
      // A 20 pt line adds 24 pt, a 20 + 40 pt line adds 48 pt, and a two-line
      // paragraph uses its first line for before and its last line for after.
      // Paint and table measurement use the same base.
      const lineSpaceAfterPx = isLast && para.spaceAfterPct != null
        ? pctSpacingUnit * (para.spaceAfterPct / 100000)
        : spaceAfterPx;
      const lineSpaceBeforePx = isFirst && para.spaceBeforePct != null
        ? pctSpacingUnit * (para.spaceBeforePct / 100000)
        : spaceBeforePx;
      // ECMA-376 §21.1.2.1.1 bodyPr@spcFirstLastPara (default false): the
      // first paragraph's space before and the last paragraph's space after
      // are not respected at the edges of the text body. PowerPoint PDF
      // controls agree for t/ctr/b anchors in both pts and pct: with the
      // attribute absent or 0 the edge spacing moves no glyph, and only 1
      // applies it. A trailing empty paragraph turns the previous spcAft into
      // inter-paragraph spacing, which is respected.
      const respectEdges = body.spcFirstLastPara === true;
      const lastParagraph = paraIdx === body.paragraphs.length - 1;
      const linePx  = lineHeight
        + (isLast && (respectEdges || !lastParagraph) ? lineSpaceAfterPx : 0);
      const topGap  = isFirst && (respectEdges || paraIdx > 0) ? lineSpaceBeforePx : 0;
      // Preserve the signed first-line indent in draw, wrapping and spAutoFit
      // measurement alike. Continuation lines remain at marL.
      let textXOffset = isFirst ? firstLineIndentPx : 0;
      let alignment = para.alignment;
      // A display equation follows its own justification, but not beside a list
      // marker: that line is aligned like text, whatever m:jc says. Only
      // algn="ctr" with an explicit m:jc="center" centres it as it does text.
      // Right-to-left paragraphs are not measured.
      const equation = !para.rtl && !(isFirst && paragraphHasBullet(para))
        && line.segments.every((s) => s.math?.display) ? line.segments[0]?.math : undefined;
      const grouped = equation?.jc === undefined || equation.jc === 'centerGroup';
      if (!equation?.continues || !grouped) equationGroup = undefined;
      if (equation) {
        const marginPx = emuToPx(drawingMlFirstLine(para.marL, para.indent).text, scale);
        let width = line.segments.reduce((sum, s) => sum + s.math!.width, 0);
        let first = allLines.length;
        let start = marLPx + textXOffset;
        if (equationGroup) {
          // The equations of one m:oMathPara start together, and the widest of
          // them is where it would be alone (PowerPoint's PDF of two and three
          // equations with every m:jc; its `center` centres each).
          width = Math.max(equationGroup.width, width);
          ({ first, start } = equationGroup);
        }
        if (grouped) equationGroup = { first, start, width };
        if (alignment === 'ctr' && equation.jc === 'center') textXOffset = marginPx - marLPx;
        else {
          alignment = 'l';
          textXOffset = drawingMlEquationX(equation.jc, colWidth, marginPx, width, start) - marLPx;
        }
        for (let k = first; k < allLines.length; k++) Object.assign(allLines[k], { textXOffset, alignment });
      }

      // Picture bullets, like char/number markers, are drawn only on the
      // paragraph's first line and only when that line carries content (an
      // empty paragraph gets no marker — PowerPoint behaviour, mirroring
      // resolveBulletLabel's empty-paragraph handling).
      const lineHasContent = line.segments.some(
        (s) => (s.text && s.text.length > 0) || s.math != null,
      );
      const entryBulletImage = isFirst && lineHasContent ? bulletImage : null;

      allLines.push({
        line, linePx, lineHeight, baselineLineHeight, topGapPx: topGap,
        naturalLineHeight: metricNaturalAscent === undefined
          ? naturalSingle : metricNaturalAscent + metricNaturalDescent!,
        metricNaturalAscent,
        textXOffset,
        bulletLabel: isFirst ? bulletLabel : '',
        bulletFont, bulletColor, bulletFollowsText, markerPx, markerWidth,
        bulletImage: entryBulletImage,
        textX, textMaxW,
        alignment,
        isLastLine: isLast,
        para,
        useResolvedFontMetrics: metricAscent === undefined && useResolvedFontMetrics,
        metricAscent,
        metricNaturalDescent,
      });
      const lineTop = totalHeight + topGap;
      totalHeight += linePx + topGap;
      const requiredLineHeight = useResolvedFontMetrics && metricAscent === undefined
        ? Math.max(lineHeight, resolvedFontLine)
        : lineHeight;
      requiredHeight = Math.max(
        requiredHeight,
        totalHeight,
        // The space after actually applied to this line: percentage and
        // spcFirstLastPara edge rules included (linePx above).
        lineTop + requiredLineHeight + (linePx - lineHeight),
      );
    }
  }

  return { allLines, totalHeight, requiredHeight, metricOk };
  }; // end buildLayout

  // Try PowerPoint's metric line model first; a body with any face outside
  // it is laid out again with the ordinary model.
  let useMetricLines = true;
  const layoutAt = (fontScale: number, spacingScale?: number) => {
    let layout = buildLayout(fontScale, useMetricLines, spacingScale);
    if (useMetricLines && !layout.metricOk) {
      useMetricLines = false;
      layout = buildLayout(fontScale, false, spacingScale);
    }
    return layout;
  };
  let { allLines, requiredHeight } = layoutAt(1.0);

  // ── normAutoFit ──────────────────────────────────────────────────────────
  // ECMA-376 §21.1.2.1.3 gives an omitted fontScale the value 100% and an
  // omitted lnSpcReduction the value 0%. PowerPoint did not synthesize a
  // fontScale while opening, exporting, or saving an unchanged file.
  // Mac PowerPoint PDF controls kept 24 pt text at 100% with no stored scale
  // across fitting and overflowing boxes (44–140 pt), 90–120% line spacing,
  // point/percentage paragraph spacing, a trailing paragraph, installed and
  // substituted fonts, and slide-local/layout-inherited placeholders. Stored
  // 50% and 80% scales were honored even when they did not fit the content.
  // Therefore our own text metrics must not manufacture a new scale here.
  if (body.autoFit === 'norm') {
    if (!(body.fontScale != null && body.fontScale > 0) && body.shrinkOnOverflow && !measureOnly) {
      // ODF style:shrink-to-fit (model sources): LibreOffice stores no scale
      // and derives it while formatting (editeng ImpEditEngine::
      // ScaleContentToFitWindow). When the text overflows the frame's
      // content height it tries these (font, spacing) levels in order and
      // keeps the first that fits, else the last. The spacing factor scales
      // single/proportional line heights and paragraph spacing.
      // The content must fit the frame both ways (ODF §20.360): a line may
      // overflow the width (no-wrap text, or an unbreakable piece wider
      // than the column), and with several text columns the height that
      // must fit is each column's share as the lines are distributed below.
      const available = Math.max(0, bh - tPad - bPad);
      const heightOverflows = (lines: LineEntry[], height: number): boolean => {
        if (numCol <= 1 || height <= available) return height > available;
        const perColumn = Math.ceil(lines.length / numCol);
        for (let start = 0; start < lines.length; start += perColumn) {
          let columnHeight = 0;
          for (const entry of lines.slice(start, start + perColumn)) {
            columnHeight += entry.topGapPx + entry.linePx;
          }
          if (columnHeight > available + 0.5) return true;
        }
        return false;
      };
      const overflows = (lines: LineEntry[], height: number) =>
        heightOverflows(lines, height) || lines.some((entry) => lineOverflowsWidth(ctx, entry));
      if (overflows(allLines, requiredHeight)) {
        for (const [font, spacing] of LIBREOFFICE_SHRINK_LEVELS) {
          ({ allLines, requiredHeight } = layoutAt(font, spacing));
          if (!overflows(allLines, requiredHeight)) break;
        }
      }
    }
  }

  // ── measure-only: return the content height the text body needs ─────────
  // Used by renderTable to grow rows to fit their tallest cell (observed
  // PowerPoint behaviour; ECMA-376 §21.1.3.18 only defines the row height).
  // Returns padding + laid-out text height.
  if (measureOnly) {
    // A growth-rule table cell holds its line boxes. On the reference-metric
    // line model it also holds, below the last box, the last line's natural
    // descent where that reaches further (on the ordinary model
    // metricBlockAnchorHeight is requiredHeight, so only the boxes count): PowerPoint
    // for Mac control6 (Arial 20pt, a:tr@h 24pt, zero margins) grows two
    // lines at exact 16pt to 32.55pt, the two 16pt boxes less the last
    // line's spaced descent (4pt) plus its natural one (4.555pt), the same
    // block the vertical anchor places (metricBlockAnchorHeight). Glyph ink
    // takes no part: ink above the first box (-2.31pt; "ÂÊ" at exact 14pt,
    // -6.88pt) and a subscript's ink below the row (26.74pt in a 24pt row)
    // overflow the row there.
    return tPad + (paintedLineBox
      ? Math.max(requiredHeight, metricBlockAnchorHeight(allLines, requiredHeight))
      : requiredHeight) + bPad;
  }

  // ── anchor="b" with bh=0: auto-height growing upward from by ────────────
  // When cy=0 and anchor="b", off_y is the bottom anchor; shape grows upward.
  const anchor = body.verticalAnchor ?? 't';
  let effectiveBy = by;
  let effectiveBh: number;
  if (bh === 0 && anchor === 'b') {
    effectiveBh = tPad + requiredHeight + bPad;
    effectiveBy = by - effectiveBh;
  } else {
    // spAutoFit (§21.1.2.1.4) asks the editor to resize the shape to its text,
    // and PowerPoint writes the resized extents when it saves. Rendering and
    // PDF export keep the authored extents (#1610 controls: 60 pt and 300 pt
    // boxes holding 100 pt text, anchor t and ctr, are laid out exactly as
    // with noAutofit; a centred block overflows both edges). Only a zero
    // height, which has no box to anchor in, still takes the content height.
    effectiveBh = body.autoFit === 'sp' && bh === 0
      ? tPad + requiredHeight + bPad
      : bh;
  }

  // ── Vertical anchor ─────────────────────────────────────────────────────
  // PowerPoint anchors the metric block by its last line's natural descent,
  // not by the spaced one: an lnSpc/spcPts change below the last baseline
  // does not move a bottom-anchored block (#1610 controls: two 100 pt lines
  // at 80/90/150 % and 100/140 pt, ctr and b, Arial and Meiryo; normAutofit
  // lnSpcReduction likewise).
  const lastMetric = allLines[allLines.length - 1];
  // Model sources with shrink-to-fit fitted the text per column: when the
  // lines are distributed over columns (below), the block anchored is the
  // tallest column, not all lines stacked.
  const columnedHeight = (() => {
    if (!body.shrinkOnOverflow || numCol <= 1 || bh === 0 || allLines.length === 0) return null;
    const trailing = Math.max(0, lastMetric.linePx - lastMetric.lineHeight);
    if (requiredHeight - trailing <= Math.max(0, bh - tPad - bPad) + 0.5) return null;
    const perColumn = Math.ceil(allLines.length / numCol);
    let tallest = 0;
    for (let start = 0; start < allLines.length; start += perColumn) {
      let height = 0;
      for (const entry of allLines.slice(start, start + perColumn)) height += entry.topGapPx + entry.linePx;
      tallest = Math.max(tallest, height);
    }
    return tallest;
  })();
  const anchorHeight = columnedHeight ?? metricBlockAnchorHeight(allLines, requiredHeight);
  let cursorY: number;
  const contentH = Math.max(0, effectiveBh - tPad - bPad);
  if (anchor === 'ctr') {
    cursorY = effectiveBy + drawingMlBlockTop('ctr', {
      left: lPad, top: tPad, width: bw - lPad - rPad, height: contentH,
    }, anchorHeight);
  } else if (anchor === 'b') {
    cursorY = effectiveBy + effectiveBh - bPad - anchorHeight;
  } else {
    cursorY = effectiveBy + tPad;
  }

  // ── Pass 2: render ───────────────────────────────────────────────────────
  ctx.save();
  // penX / baseline are computed manually below, so the canvas text origin
  // must be normalized before fillText() or alignment/anchor math will drift.
  ctx.textAlign = 'left';
  ctx.textBaseline = 'alphabetic';
  // ECMA-376 §20.1.2.3.6 (a:bodyPr): PowerPoint does NOT clip text that
  // overflows its shape — the text simply renders past the shape bounds and
  // can overlap with adjacent elements. Our previous behavior clipped, which
  // cropped long text in fixed-height boxes. Only clip when the caller has
  // opted into wrap=none AND a finite x-axis rectangle (rare), which we
  // approximate here by skipping clipping entirely for the default bodyPr.
  // `body.wrap === "none"` means horizontal non-wrap; it doesn't affect
  // clipping per spec either, so we just don't clip.

  // Multi-column flow state. PowerPoint's actual behaviour with `numCol`:
  //
  // - If the total content height fits within a single column, ALL paragraphs
  //   stay in column 0 even when `numCol > 1`. (Sample-2 slide-13's "従来"
  //   box has 4 paragraphs in a `numCol="2"` body; PowerPoint stacks them
  //   vertically because they fit, not 2+2.)
  // - Otherwise, paragraphs are distributed *balanced* (each column gets
  //   roughly ⌈N/numCol⌉ entries) so parallel rows across columns line up.
  //   (Sample-2 slide-13's "新機能" box has 9 paragraphs that overflow a
  //   single column; the right column starts with a blank paragraph so the
  //   blue 利用履歴/価値観/属性詳細 sit at the same y as 年齢/性別/居住地.)
  //
  // A pure overflow-driven advance would either pack column 0 maximally and
  // shift the right column up (breaking row alignment) or never collapse
  // multi-col to single when content fits.
  //
  // We pre-compute, for each entry, which column it belongs to. Column 0
  // starts at the initial cursorY; each subsequent column resets the cursor
  // and shifts X by colWidth + spcCol.
  const colTopY = cursorY;
  const colWidthShift = numCol > 1
    ? (bw - lPad - rPad - (numCol - 1) * spcColPx) / numCol + spcColPx
    : 0;
  const colHeightCapacity = Math.max(0, effectiveBh - tPad - bPad);
  // When `bh === 0` (caller relies on auto-height) the capacity is unbounded
  // and content always fits, so a multi-col directive collapses to single col.
  // `spcAft` is spacing AFTER a paragraph. On the final line there is no
  // following content, so that trailing gap cannot by itself fill the column
  // and force otherwise-fitting text into the next overflow container
  // (ECMA-376 §21.1.2.1.1 bodyPr@numCol). Keep it for drawing/anchoring, but
  // exclude it from the one-column overflow decision. A common boundary case
  // is a heading plus three short bullets whose final 3pt spcAft alone crosses
  // a rounded-rectangle text-rect capacity.
  const lastEntry = allLines[allLines.length - 1];
  const trailingSpaceAfter = lastEntry
    ? Math.max(0, lastEntry.linePx - lastEntry.lineHeight)
    : 0;
  const occupiedHeight = requiredHeight - trailingSpaceAfter;
  const fitsInOneCol = bh === 0 || occupiedHeight <= colHeightCapacity + 0.5;
  const useMultiCol = numCol > 1 && !fitsInOneCol;
  const linesPerCol = useMultiCol ? Math.ceil(allLines.length / numCol) : allLines.length;
  let colIdx = 0;
  let entriesInCol = 0;

  for (const entry of allLines) {
    const { linePx, lineHeight, topGapPx, textXOffset, bulletLabel, bulletFont, bulletColor, bulletFollowsText, bulletImage, alignment, isLastLine, useResolvedFontMetrics, metricAscent } = entry;
    // Not const: resolved tab widths go on a copy (the laid-out line may be a
    // table's measured layout, tableParagraphLayout, and stays unmodified).
    let line = entry.line;
    // Balanced column advance: when the current column has reached its share
    // of paragraphs, jump to the next one. PowerPoint never breaks a single
    // line across columns and never spills past the last column — anything
    // beyond the last column simply runs past the bbox, matching PPT.
    if (numCol > 1 && colIdx < numCol - 1 && entriesInCol >= linesPerCol) {
      colIdx++;
      entriesInCol = 0;
      cursorY = colTopY;
    }
    cursorY += topGapPx;
    entriesInCol++;
    // The painted line box: in flow, or (mongolianVert) reflected across the
    // inset rectangle, which also reflects the anchored block and keeps the
    // insets where eaVert has them. The axis is the midpoint of the two inset
    // edges as authored, even when insets wider than the box cross.
    const lineTop = linesReflected
      ? (effectiveBy + tPad) + (effectiveBy + effectiveBh - bPad) - cursorY - lineHeight
      : cursorY;
    // §21.1.2.1.1 bodyPr@rtlCol: columns fill right-to-left — mirror the
    // visual column index. LTR bodies (rtlCol false/absent) are unchanged.
    const visCol = body.rtlCol ? numCol - 1 - colIdx : colIdx;
    const xShift = visCol * colWidthShift;
    const textX = entry.textX + xShift;
    const textMaxW = entry.textMaxW;

    // Bidi: base direction from a:pPr@rtl (the parser already flips the default
    // alignment l→r for rtl paragraphs). Engage only when the base is RTL or a
    // line carries strong-RTL characters, so LTR slides keep their exact path.
    const baseRtl = entry.para.rtl === true;
    const paraNeedsBidi = baseRtl || segmentsHaveRtl(line.segments);
    const hasTab = line.segments.some((seg) => seg.isTab);

    if (hasTab) {
      // §21.1.2.1.x: resolve every inline tab in the logical READING frame.
      // UAX#9 L2 later mirrors the resulting cells physically for an RTL base.
      const marLPxE = emuToPx(entry.para.marL, scale);
      const marRPxE = emuToPx(entry.para.marR, scale);
      // The reading pen starts at the leading indent PLUS the draw-side
      // first-line indent (textXOffset): a stop is an ABSOLUTE distance from the
      // leading text-inset edge (§21.1.2.1), so the indent moves where content
      // STARTS, not where a stop sits — omitting it would widen every gap by the
      // indent and slide the cells past their stops.
      const leadingIndentPx = marLPxE + textXOffset;
      const limitPx = textMaxW + marLPxE + marRPxE;
      const tabFontSeg = line.segments.find((seg) => seg.isTab) as LayoutSegment;
      ctx.font = tabFontSeg.font;
      const noStopGap = entry.para.defTabSz === 0 ? 0 : ctx.measureText(FONT_SPACE_SENTINEL).width;
      const items = line.segments.map((seg) => {
        if (seg.isTab) return { isTab: true, width: 0 };
        if (seg.math) return { isTab: false, width: (seg.leadingLetterSpacingPx ?? 0) + seg.math.width };
        ctx.font = seg.font;
        return {
          isTab: false,
          width: seg.text
            ? (seg.leadingLetterSpacingPx ?? 0) + segmentAdvance(ctx, seg)
            : 0,
        };
      });
      const stops = paragraphTabStops(entry.para, scale, rc);
      // Match the wrap pass: use the resolved grid or PowerPoint's 1-inch
      // default. An authored zero leaves tabs without a reachable stop in place
      // (PowerPoint PDF controls, #2376).
      const defTabSzPx = emuToPx(entry.para.defTabSz ?? EMU_PER_INCH, scale);
      const widths = resolveTabWidths(items, stops, leadingIndentPx, limitPx, noStopGap, defTabSzPx);
      line = {
        ...line,
        segments: line.segments.map((seg, i) => seg.isTab ? { ...seg, tabWidthPx: widths[i] } : seg),
      };
    }

    // Measure line width and the metrics of the fonts Canvas actually resolved.
    // spAutoFit is a live recalculation, so its baseline must use the same
    // resolved metrics as the line-height pass above. Ordinary text retains the
    // established PowerPoint-compatible baseline.
    const hasGradient = line.segments.some(seg => seg.gradientFill);
    let hasEquation = false;
    let lineWidth = 0;
    let maxAscent = 0;
    let mathDescent = 0;
    let resolvedFontAscent = 0;
    let resolvedFontHeight = 0;
    for (const seg of line.segments) {
      if (seg.isTab) {
        lineWidth += seg.tabWidthPx ?? 0;
        continue;
      }
      if (seg.math) {
        hasEquation = true;
        lineWidth += (seg.leadingLetterSpacingPx ?? 0) + seg.math.width;
        maxAscent = Math.max(maxAscent, segmentInk(seg, null).ascent);
        mathDescent = Math.max(mathDescent, seg.math.descent);
        continue;
      }
      ctx.font = seg.font;
      const m = ctx.measureText(seg.text || FONT_BASELINE_SENTINEL);
      lineWidth += seg.leadingLetterSpacingPx ?? 0;
      lineWidth += seg.text ? segmentAdvance(ctx, seg) : 0;
      maxAscent = Math.max(maxAscent, segmentInk(seg, m).ascent);
      if (useResolvedFontMetrics) {
        const fontAscent = m.fontBoundingBoxAscent ?? 0;
        const fontHeight = fontAscent + (m.fontBoundingBoxDescent ?? 0);
        if (fontHeight > resolvedFontHeight) {
          resolvedFontHeight = fontHeight;
          resolvedFontAscent = fontAscent;
        }
      }
    }
    const baselineOffset = useResolvedFontMetrics && resolvedFontHeight > 0
      ? anchor === 't' && maxAscent > 0
        // PowerPoint's spAutoFit recalculation normally seats the visible ink
        // at the top inset. A top-anchored percentage a:lnSpc is the one
        // exception confirmed by the Office boundary matrix: it retains the
        // authored percentage box and centers a taller resolved fallback in
        // that box. Absolute-point spacing and non-top anchors retain the
        // established behavior; applying this correction there moves them
        // away from the PowerPoint output.
        ? entry.para.spaceLine?.type === 'pct'
          ? Math.max(
              maxAscent,
              resolvedFontAscent + (entry.baselineLineHeight - resolvedFontHeight) / 2,
            )
          : maxAscent
        : Math.max(
            maxAscent,
            resolvedFontAscent + Math.max(0, lineHeight - resolvedFontHeight) / 2,
          )
      // A growth-rule table cell seats a line of glyph runs by its line box,
      // as it was sized: glyph ink may cross the row edges (PowerPoint for
      // Mac control6, see the measureOnly return), so tall ink does not push
      // the baseline. control6 covers glyph ink only: the line of an equation,
      // whose own box sizes it, keeps the placement that seats the box below
      // the line top.
      : paintedLineBox && !hasEquation
        ? lineHeight * 0.8
        : ordinaryBaselineOffset(lineHeight, maxAscent, mathDescent);
    // Under pPr@fontAlgn t / ctr / b, metricAscent is the line's alignment
    // reference and each run sits at its own offset from it. A list marker
    // follows the line's first run.
    const referenceY = metricAscent !== undefined
      ? lineTop + metricAscent
      : lineTop + baselineOffset;
    const baseline = referenceY
      + (line.segments.find((seg) => !seg.isTab && !seg.math && !!seg.text)?.fontAlgnOffsetPx ?? 0);

    const bulletBmp = bulletImage && fetchImage ? pictureBullet(bulletImage.imagePath, rc, fetchImage) : undefined;
    // The text region of this line: the first-line start narrows it at the
    // leading edge, the right one of an rtl paragraph.
    const regionLeft = baseRtl ? textX : textX + textXOffset;
    const regionWidth = textMaxW - textXOffset;
    const hangingSpace = body.wrap !== 'none' && !hasTab && (alignment !== 'l' || baseRtl)
      && !(sourceLineEnds && line.endsWithBreak)
      ? drawingMlHangingSpace(line.segments, (seg) => seg.isTab || seg.math ? undefined : seg.text, (seg, text) => {
          ctx.font = seg.font;
          return segmentAdvance(ctx, seg, text) + (seg.leadingLetterSpacingPx ?? 0);
        }) : 0;
    const contentWidth = lineWidth - hangingSpace;
    // rPr@spc also follows the last glyph of a line, which moves a centred or
    // right-aligned line off its edge (PowerPoint's PDFs). The application
    // whose table rows follow their own rule does so at a wrap only.
    // A right-to-left line has it at the right edge too, beside its first glyph.
    const endSpacing = alignment !== 'l' && !hasTab
      && !(sourceLineEnds && (paraNeedsBidi || isLastLine || hangingSpace === 0))
      ? (baseRtl ? line.segments : [...line.segments].reverse()).find((seg) => seg.math || seg.text.trim())?.letterSpacingPx ?? 0 : 0;
    // An rtl line that is not stretched stays at its leading, right edge.
    const alignedRight = alignment === 'r' || (baseRtl && alignment !== 'l' && alignment !== 'ctr');
    // In a body that wraps, a right-aligned line wider than its region starts at
    // the region's left edge, with or without letter spacing or a list marker; a
    // centred one, or any line of a body that does not wrap, goes past it
    // (PowerPoint's PDF).
    const mayPassLeft = !alignedRight || baseRtl || sourceLineEnds || body.wrap === 'none';
    // Tab stops are absolute from the leading text-inset edge; paragraph
    // alignment must not add a second offset (#913/#916).
    const contentX = hasTab
      ? baseRtl ? regionLeft + regionWidth - lineWidth : regionLeft
      : drawingMlLineX(alignedRight ? 'r' : alignment, regionLeft, regionWidth, contentWidth + endSpacing, false, mayPassLeft);
    let penX = baseRtl ? contentX - hangingSpace : contentX;
    // The marker keeps its distance to the text wherever the alignment puts it.
    const { markerPx, markerWidth } = entry;
    const marginPx = emuToPx(entry.para.marL, scale);
    const markerX = baseRtl
      ? textX + textMaxW + marginPx - markerPx - markerWidth
        + (hasTab ? 0 : contentX + contentWidth - (regionLeft + regionWidth))
      : textX - marginPx + markerPx + contentX - regionLeft;

    // Justified alignment (ECMA-376 §20.1.10.59 ST_TextAlignType): just/justLow
    // fill the column by widening inter-word + inter-CJK gaps with the
    // paragraph's last line left natural; dist/thaiDist do the same on every
    // line. Segments are merged by style in layout, so justifyLine splits each
    // line inside its text at the gaps and returns draw pieces carrying `jext`
    // (px to advance after each piece). penX already starts at the left edge
    // (the `else` above). Disabled under bidi (visual≠logical order).
    const justifyMode =
      alignment === 'just' || alignment === 'justLow' ? 'just' as const
      : alignment === 'thaiDist' ? 'thaiDist' as const
      : alignment === 'dist' ? 'dist' as const
      : null;
    // Tab-delimited cells keep their natural widths; the inline gaps provide
    // their stop alignment and must not participate in justification.
    // A `just` line ended by a manual <a:br> is left-aligned like the last line
    // (§20.1.10.59 + §21.1.2.2.1); `dist` ignores this and fills every line
    // (justifyLine only suppresses the last line for `just`).
    const endsLogicalLine = isLastLine || (line.endsWithBreak ?? false);
    const drawSegs = justifyMode && !paraNeedsBidi && !hasTab
      && drawingMlLineShouldJustify(alignment, isLastLine, line.endsWithBreak ?? false)
      ? justifyLine(line.segments, regionWidth, contentWidth, justifyMode, endsLogicalLine)
      : null;
    const segs: (LayoutSegment & Partial<Justified>)[] = drawSegs ?? line.segments;

    // Visual draw order: under bidi, reorder segments per UAX#9 (rule L2) and
    // draw each with ctx.direction matching its resolved direction. textAlign
    // is already 'left', so penX stays the segment's left edge.
    const visual: LineVisualOrder | null = paraNeedsBidi
      ? computeLineVisualOrder(line.segments, baseRtl)
      : null;
    const visualBoundarySpacing = (previousLi: number, currentLi: number): number => {
      if (Math.abs(previousLi - currentLi) !== 1) return 0;
      const after = line.segments[Math.max(previousLi, currentLi)];
      // `after` owns the logical boundary metadata. Place that advance between
      // the two segments in VISUAL order, even when bidi reverses them.
      return after.leadingLetterSpacingPx ?? 0;
    };
    let gradientFrame: GlyphGradientFrame | undefined;
    if (hasGradient) {
      // PowerPoint control export: all fills share the aligned line extent,
      // including solid runs and the marker, with trailing whitespace removed.
      // Seat the natural 100% box at the painted baseline even when lnSpc
      // changes the pitch. Vertical bodies already use their rotated line axes.
      const h = entry.naturalLineHeight;
      const naturalOffset = entry.metricNaturalAscent ?? (
        useResolvedFontMetrics && resolvedFontHeight > 0
          ? anchor === 't' && maxAscent > 0
            ? entry.para.spaceLine?.type === 'pct'
              ? Math.max(maxAscent, resolvedFontAscent + (h / 1.2 - resolvedFontHeight) / 2)
              : maxAscent
            : Math.max(maxAscent, resolvedFontAscent + Math.max(0, h - resolvedFontHeight) / 2)
          : paintedLineBox && !hasEquation ? h * 0.8 : ordinaryBaselineOffset(h, maxAscent, mathDescent)
      );
      let advance = 0;
      let left = Infinity;
      let right = -Infinity;
      for (let vi = 0; vi < segs.length; vi++) {
        const li = visual ? visual.order[vi] : vi;
        const seg = segs[li];
        if (vi > 0) advance += visualBoundarySpacing(visual ? visual.order[vi - 1] : vi - 1, li);
        if (seg.isTab) {
          advance += seg.tabWidthPx ?? 0;
          continue;
        }
        ctx.font = seg.font;
        const width = seg.math?.width ?? segmentAdvance(ctx, seg);
        const trimmed = seg.text.trimEnd();
        const stretch = (seg.splitBefore?.length ?? 0) * (seg.perGap ?? 0);
        if (seg.math || trimmed) {
          const contentWidth = trimmed === seg.text || seg.math
            ? width : segmentAdvance(ctx, seg, trimmed);
          const trailing = width - contentWidth;
          const start = penX + advance + (visual?.rtl[li] ? trailing : 0);
          left = Math.min(left, start);
          right = Math.max(right, start + contentWidth + stretch);
        }
        advance += width + stretch + (seg.jext ?? 0);
      }
      if (Number.isFinite(left)) {
        // Preserve the aligned pen and any leading whitespace.
        if (!baseRtl) left = Math.min(left, penX);
        if (bulletLabel || bulletBmp) {
          left = Math.min(left, markerX);
          right = Math.max(right, markerX + markerWidth);
        }
        gradientFrame = { x: left, y: referenceY - naturalOffset, w: right - left, h };
      }
    }

    // Draw bullet.
    if (bulletLabel) {
      ctx.font = bulletFont;
      // §21.1.2.4.5 buClrTx and the default follow the first run's pattern
      // or gradient in the PowerPoint controls. A solid marker colour can
      // come from buClr or a level style.
      const firstTextSegment = line.segments.find(seg => !seg.isTab && !seg.math && !!seg.text);
      ctx.fillStyle = bulletFollowsText && (firstTextSegment?.patternFill || firstTextSegment?.gradientFill)
        ? resolveSegmentTextPaint(ctx, firstTextSegment, markerX, baseline, scale, gradientFrame)
        : bulletColor;
      const prevDir = ctx.direction;
      if (baseRtl) ctx.direction = 'rtl';
      ctx.fillText(bulletLabel, markerX, baseline);
      if (baseRtl) ctx.direction = prevDir;
    }

    // Picture bullet (`<a:buBlip>`, ECMA-376 §21.1.2.4.2). The bitmap sits on
    // the text baseline at the same gutter x a char bullet uses. The image was
    // warmed by renderSlide's prefetch pass; if its decode hasn't resolved yet
    // (or fetchImage is absent), draw nothing — the marker simply appears once
    // the image source is ready, never blocking the frame.
    if (bulletImage && fetchImage) {
      if (bulletBmp) {
        // The bullet HEIGHT is the text-derived size (× buSzPct); the WIDTH is
        // derived from the decoded bitmap's intrinsic aspect ratio so a
        // non-square marker isn't squished. §21.1.2.4.2 is silent on the exact
        // dimensions; this mirrors the PowerPoint runtime, which scales the
        // picture to the line text height while preserving its aspect ratio.
        const h = bulletImage.sizePx;
        // bottom-aligned to the baseline
        ctx.drawImage(bulletBmp, markerX, baseline - h, markerWidth, h);
      }
    }

    const segCount = segs.length;
    for (let vi = 0; vi < segCount; vi++) {
      const li = visual ? visual.order[vi] : vi;
      const seg = segs[li];
      const segRtl = visual ? visual.rtl[li] : false;
      if (paraNeedsBidi) ctx.direction = segRtl ? 'rtl' : 'ltr';
      if (vi > 0) {
        const previousLi = visual ? visual.order[vi - 1] : vi - 1;
        penX += visualBoundarySpacing(previousLi, li);
      }
      if (seg.isTab) {
        penX += seg.tabWidthPx ?? 0;
        continue;
      }
      // Justification advance after this piece (0 when not justifying). Added to
      // the pen, and folded into the trailing edge of underline / strikethrough
      // and the reported onTextRun width, so decorations and the text layer span
      // the widened gap instead of leaving a hole. The last content piece always
      // has jext 0 (justifyLine never stretches after the final glyph).
      const jext = seg.jext ?? 0;
      const splitBefore = seg.splitBefore;
      const segPerGap = seg.perGap ?? 0;
      const internalStretch =
        splitBefore && splitBefore.length > 0 ? splitBefore.length * segPerGap : 0;

      // ── Equation segment: draw the cached image instead of text ──────────
      if (seg.math) {
        const w = seg.math.width;
        paintEquation(ctx, seg, penX, baseline - seg.math.ascent);
        penX += w;
        penX += jext;
        continue;
      }
      ctx.font = seg.font;
      const drawSizePx = seg.drawSizePx ?? seg.sizePx;
      // baseline shift: OOXML baseline in thousandths of a point; positive = superscript (up)
      const baselineShift = segmentBaselineShift(seg);
      const segBaseline = referenceY + (seg.fontAlgnOffsetPx ?? 0) + baselineShift;
      const ls = seg.letterSpacingPx ?? 0;

      const segShadow = seg.shadow;

      // Draw `text` at `atX` honouring this segment's letter-spacing / RTL
      // semantics. Lifted into a closure so the fill and stroke (outline) paths
      // share it, and so the split-CJK branch below can call it per piece.
      const drawWithFont = (
        target: CanvasRenderingContext2D,
        text: string,
        atX: number,
        op: 'fill' | 'stroke',
      ): void => {
        const paint = op === 'fill' ? target.fillText.bind(target) : target.strokeText.bind(target);
        if (ls !== 0 && codePointCount(text) > 1) {
          // rPr @spc (§21.1.2.3.9; ST_TextPoint §20.1.10.74): apply the
          // normalized spacing via Canvas letterSpacing and draw the whole
          // CONTEXTUALLY-shaped string in ONE paint. The layout measures this
          // same state via measureTextAdvance, so contextual CJK packing and
          // multi-code-point shaping clusters use the browser's exact advance.
          // This keeps 約物半角 contextual half-width collapse honoured, so a
          // piece's glyphs stay aligned with its contextual `dx` origin and the
          // next piece/run never overlaps — the pptx analog of docx PR #626), AND
          // preserves Arabic cursive joining for RTL. (The old LTR branch summed
          // ISOLATED measure(ch)+ls, which overran the contextual box at 約物
          // punctuation.)
          const lctx = target as CanvasRenderingContext2D & { letterSpacing?: string };
          const prev = lctx.letterSpacing;
          if (hasNativeLetterSpacing(target)) {
            lctx.letterSpacing = `${ls}px`;
            paint(text, atX, segBaseline);
            try { lctx.letterSpacing = prev || '0px'; } catch { /* inert implementation */ }
          } else {
            // Pre-letterSpacing Canvas fallback. It cannot preserve contextual
            // shaping across the split, but its manual advance matches the
            // code-point approximation in measureTextAdvance.
            let x = atX;
            const cps = [...text];
            for (let index = 0; index < cps.length; index++) {
              const ch = cps[index];
              paint(ch, x, segBaseline);
              if (index < cps.length - 1) x += target.measureText(ch).width + ls;
            }
          }
        } else {
          paint(text, atX, segBaseline);
        }
      };

      // `splitBefore` is set when justifyLine annotated this segment with
      // internal CJK gaps. Anchor each piece to the whole-string prefix advance
      // (via core's `justifiedPiecePositions`) to absorb 約物半角 drift — see
      // packages/core/src/text/justify-positions.ts for the invariant proof.
      const measureCb = (s: string): number => measureTextAdvance(ctx, s, ls);
      const pieces =
        splitBefore && splitBefore.length > 0
          ? justifiedPiecePositions([...seg.text], splitBefore, segPerGap, measureCb)
          : null;

      // A run is FULLY distributed when justifyLine opened a gap at EVERY internal
      // inter-glyph boundary (splitBefore.length === cps.length - 1) — e.g. a
      // pure-CJK `algn="just"/"dist"` line. Drawing one single-glyph piece per code
      // point (the `pieces` loop) routes through drawWithFont's `else → paint(ch)`:
      // each piece has one code point, so the `ls !== 0 && codePointCount(text) > 1`
      // letterSpacing branch never fires, and every glyph is painted ISOLATED even
      // when ls is non-zero. That loses the browser's JIS X 4051 約物連続 packing — a
      // closing-class punct immediately followed by an opening bracket ("：［",
      // "、［", "）（") packs ~half-em in measureText (a bracket next to a plain
      // kanji/kana does NOT pack). The isolated full-width bracket then overruns its
      // successor (the justify analog of docx PR #630). The fix: a gap at EVERY
      // boundary ⇒ uniform per-glyph pitch (ls + segPerGap), so draw the whole
      // CONTEXTUALLY-shaped run in ONE paint with ctx.letterSpacing = ls+segPerGap:
      // glyph i lands at measure(prefix_i)+i·(ls+segPerGap) — the exact justified
      // position — so the packing is honoured and nothing overlaps; the final glyph
      // reaches the segment box edge (segW). measureCb already ran (pieces built
      // above) at the natural advance, so no measureText sees this letterSpacing.
      const cps = [...seg.text];
      const fullyDistributed =
        !!splitBefore && splitBefore.length === cps.length - 1 && cps.length > 1;
      const drawRun = (target: CanvasRenderingContext2D, op: 'fill' | 'stroke', paint?: TextPaint): void => {
        if (eaVertUpright) {
          // ECMA-376 §20.1.10.83 eaVert: paint each glyph with its UAX#50 vertical
          // orientation (CJK/kana upright, Latin sideways, brackets/comma
          // substituted, ー rotated). The segment's cell positions are already set
          // by the horizontal layout (penX / segW), so only the glyph orientation
          // changes. A FULLY-DISTRIBUTED line (algn just/dist opening a gap at every
          // inter-glyph boundary — e.g. 均等割り付け of a pure-CJK column) carries its
          // uniform justification pitch in `segPerGap`; fold it into the per-glyph
          // advance so the column SPREADS to fill the length instead of bunching at
          // the top (mirrors the horizontal fully-distributed fast-path below).
          // Partial `just` distribution (mixed Latin/CJK pieces) is a rare eaVert
          // edge and is not redistributed here.
          const eaPitch = fullyDistributed ? ls + segPerGap : ls;
          const drawVertical = (destination: CanvasRenderingContext2D) => {
            if (!seg.uprightDigits) {
              drawEaVertRun(destination, seg.text, penX, segBaseline, drawSizePx, eaPitch, op);
              return;
            }
            const { ascent, descent } = seg.uprightDigits;
            const aboveMiddle = (ascent - descent) / 2;
            destination.save();
            destination.translate(penX + (ascent + descent) / 2, segBaseline - aboveMiddle);
            destination.rotate(-Math.PI / 2);
            destination.textAlign = 'center';
            destination.textBaseline = 'alphabetic';
            if (op === 'fill') destination.fillText(seg.text, 0, aboveMiddle);
            else destination.strokeText(seg.text, 0, aboveMiddle);
            destination.restore();
          };
          if (paint !== undefined && seg.gradientFill
            && (op === 'fill' || (!seg.outline?.color && !seg.outline?.fill))) {
            paintTransformedGradientText(target, drawVertical, paint);
          } else drawVertical(target);
          return;
        }
        if (fullyDistributed) {
          const paint = op === 'fill'
            ? target.fillText.bind(target)
            : target.strokeText.bind(target);
          const pitch = ls + segPerGap;
          if (hasNativeLetterSpacing(target)) {
            const lctx = target as CanvasRenderingContext2D & { letterSpacing: string };
            const prev = lctx.letterSpacing;
            lctx.letterSpacing = `${pitch}px`;
            paint(seg.text, penX, segBaseline);
            try { lctx.letterSpacing = prev || '0px'; } catch { /* inert implementation */ }
          } else {
            // Old/inert Canvas: use the same code-point pitch approximation as
            // measureTextAdvance so distributed layout and paint stay aligned.
            let x = penX;
            for (let index = 0; index < cps.length; index++) {
              const ch = cps[index];
              paint(ch, x, segBaseline);
              if (index < cps.length - 1) x += target.measureText(ch).width + pitch;
            }
          }
        } else if (pieces) {
          for (const { text: pieceText, dx } of pieces) {
            drawWithFont(target, pieceText, penX + dx, op);
          }
        } else {
          drawWithFont(target, seg.text, penX, op);
        }
      };

      const setRunTextState = (target: CanvasRenderingContext2D) => {
        target.font = seg.font;
        target.textAlign = ctx.textAlign;
        target.textBaseline = ctx.textBaseline;
        target.direction = ctx.direction;
      };
      const measureGlyphInk = (target: CanvasRenderingContext2D) => measurePaintBounds(target, scratch => {
        scratch.setTransform(target.getTransform());
        setRunTextState(scratch);
        drawRun(scratch, 'fill');
      });
      const shadeGlyph = usesPathShade(seg.gradientFill);
      const pathBounds = shadeGlyph ? measureGlyphInk(ctx) : undefined;
      const glyphPaint = resolveSegmentTextPaint(ctx, seg, penX, segBaseline, scale, gradientFrame, pathBounds);
      ctx.fillStyle = glyphPaint;

      // Run-level text highlight (rPr > a:highlight, ECMA-376 §21.1.2.3.4).
      // Box advance = glyph measure + letter spacing + justification stretch
      // (internal CJK pitch + trailing `jext`).
      if (seg.highlight && seg.text) {
        const hlW = segmentAdvance(ctx, seg)
          + internalStretch
          + jext;
        paintHighlight(ctx, penX, segBaseline, hlW, drawSizePx, seg.highlight, glyphPaint, seg.lineMetric);
      }

      // noFill is the GLYPH fill choice (§21.1.2.3.9).  It does not erase an
      // independently authored a:ln outline, uFill underline, highlight, or
      // the text-selection geometry.  Keep those consumers in the common path.

      // A run-level reflection is painted before the glyphs themselves, using
      // the same device-space effect pipeline as shape reflections. Keeping the
      // draw closure target-agnostic preserves letter spacing, justification,
      // vertical glyph orientation, and outlines without rasterizing the whole
      // text body as one effect image.
      const segReflection = seg.reflection;
      if (segReflection && seg.text && !seg.noFill) {
        const deviceW = (ctx.canvas as { width: number }).width || 0;
        const deviceH = (ctx.canvas as { height: number }).height || 0;
        if (deviceW > 0 && deviceH > 0) {
          ctx.font = seg.font;
          const metrics = ctx.measureText(seg.text);
          const ascent = Number.isFinite(metrics.actualBoundingBoxAscent)
            ? metrics.actualBoundingBoxAscent
            : drawSizePx * 0.8;
          // Zero is a valid descent for all-uppercase runs. Treating it as
          // "missing" inserts a synthetic 0.2em blank band below the glyph;
          // the reflection's strongest stA region then lands on transparency
          // and the visible strokes are almost fully faded.
          const descent = Number.isFinite(metrics.actualBoundingBoxDescent)
            ? metrics.actualBoundingBoxDescent
            : drawSizePx * 0.2;
          const left = Number.isFinite(metrics.actualBoundingBoxLeft)
            ? metrics.actualBoundingBoxLeft
            : 0;
          const right = Number.isFinite(metrics.actualBoundingBoxRight)
            ? metrics.actualBoundingBoxRight
            : metrics.width;
          const liveTransform = ctx.getTransform();
          const det = Math.abs(
            liveTransform.a * liveTransform.d - liveTransform.b * liveTransform.c,
          );
          const devScale = det > 0 ? Math.sqrt(det) : 1;
          const bbox = seg.gradientFill
            ? pathBounds ?? (shadeGlyph ? undefined : measureGlyphInk(ctx)) ?? transformedEffectBounds(liveTransform, penX - left, segBaseline - ascent,
              Math.max(1, left + right), Math.max(1, ascent + descent))
            : {
              x: (penX - left) * devScale,
              y: (segBaseline - ascent) * devScale,
              w: Math.max(1, left + right) * devScale,
              h: Math.max(1, ascent + descent) * devScale,
            };
          applyTextRunReflection(
            ctx,
            (target) => {
              if (seg.gradientFill) setRunTextState(target);
              else target.font = seg.font;
              const reflectionPaint = resolveSegmentTextPaint(target, seg, penX, segBaseline, scale,
                gradientFrame, shadeGlyph ? measureGlyphInk(target) : undefined);
              target.fillStyle = reflectionPaint;
              drawRun(target, 'fill', reflectionPaint);
            },
            bbox,
            segReflection,
            scale * devScale,
            liveTransform,
            deviceW,
            deviceH,
          );
          ctx.font = seg.font;
          ctx.fillStyle = glyphPaint;
        }
      }

      // Run-level text shadow (rPr > effectLst > outerShdw). Apply it only to
      // the primary glyph paint; the reflection above must not cast a second
      // shadow of its already-mirrored pixels.
      if (segShadow && !seg.noFill) {
        const dirRad = (segShadow.dir * Math.PI) / 180;
        // Canvas takes shadow lengths in device pixels, whatever the transform.
        const deviceScale = scale * rc.dpr;
        const dist = emuToPx(segShadow.dist, deviceScale);
        ctx.save();
        ctx.shadowColor = hexToRgba(segShadow.color, segShadow.alpha);
        ctx.shadowBlur = 2 * shadowBlurDeviation(emuToPx(segShadow.blur, deviceScale));
        ctx.shadowOffsetX = Math.cos(dirRad) * dist;
        ctx.shadowOffsetY = Math.sin(dirRad) * dist;
      }

      if (!seg.noFill) drawRun(ctx, 'fill', glyphPaint);

      if (segShadow && !seg.noFill) ctx.restore();

      ctx.font = seg.font;
      const segW = segmentAdvance(ctx, seg) + internalStretch;

      // Run-level text outline (rPr > a:ln). Strokes each glyph in addition
      // to the fill so the text reads as a thin lined character. ECMA-376
      // §20.1.2.2.24: `w` is EMU; convert to px via the same scale used for
      // fonts. Min 0.5 px so a 1-pt outline at small zoom levels stays
      // visible. Skip when width <= 0 (parser may emit width=0 for
      // explicitly empty <a:ln/>).
      const segOutline = seg.outline;
      if (segOutline && segOutline.width > 0) {
        ctx.save();
        ctx.lineWidth = Math.max(0.5, emuToPx(segOutline.width, scale));
        ctx.strokeStyle = segOutline.fill
          ? resolveFillCore(
              segOutline.fill, ctx, penX, segBaseline - drawSizePx,
              Math.max(1, segW), drawSizePx, 0, scale * PT_TO_EMU,
            ) ?? 'rgba(0,0,0,0)'
          : segOutline.color ? `#${segOutline.color}` : seg.noFill ? 'rgba(0,0,0,0)' : glyphPaint;
        if (!seg.noFill || segOutline.fill || segOutline.color) {
          ctx.lineJoin = 'round';
          drawRun(ctx, 'stroke', glyphPaint);
        }
        ctx.restore();
      }

      if (onTextRun && seg.text) {
        onTextRun({
          text: seg.text,
          inShapeX: penX - bx,
          inShapeY: lineTop - by,
          w: segW + jext,
          h: lineHeight,
          fontSize: drawSizePx,
          font: seg.font,
          shapeX: bx,
          shapeY: by,
          shapeW: bw,
          shapeH: bh,
          rotation: shapeRotation,
          hyperlink: seg.hyperlink,
          ...(seg.uprightDigits ? { __upright: true } : {}),
        });
      }

      paintRunDecorations(ctx, seg, penX, segBaseline, segW + jext, glyphPaint, scale, rc.dpr);
      penX += segW;
      penX += jext;
    }
    if (paraNeedsBidi) ctx.direction = 'ltr';

    cursorY += linePx;
  }

  ctx.restore();
}
