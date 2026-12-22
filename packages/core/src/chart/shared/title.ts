// Classic chart title helpers.
import type { ChartModel, ChartTextRun } from '../../types/chart';
import { cartesianTitleBand, chartTextFontSizePx, chartTitleFontPx, resolveManualLayoutRect, titleExtraLinesPx } from '../layout.js';
import { fillAuthoredText, fillAuthoredTextDownward, measureAuthoredTextWidth } from '../chart-text-lines.js';
import type { ChartTitleBand } from '../layout.js';
import { rawLinkedChartStyleRole } from '../effective-style.js';
import { paintChartLabelBox, titleFrameRect } from '../label-box.js';
import { chartFallbackFontStack, chartFaceWithFallback, chartFontCss, resolveThemeFontRef } from './fonts.js';
import { effectiveLinkedLabelBox } from './style-roles.js';
import { SYNTHETIC_ASCENT_EM, SYNTHETIC_DESCENT_EM } from '../../text/synthetic-em-box.js';


export interface ResolvedTitlePiece {
  text: string;
  width: number;
  font: string;
  fontPx: number;
  color: string;
}


export interface ResolvedTitleLine {
  pieces: ResolvedTitlePiece[];
  width: number;
  height: number;
  /** Set where `height` is the line box of the fonts instead of one font size. */
  ascent?: number;
}

/** A title band, with the lines to paint where they stand in the line boxes of
 *  their fonts. */
export interface MeasuredTitleBand extends ChartTitleBand { lines?: ResolvedTitleLine[] }


function chartTitleRunFont(
  chart: ChartModel,
  run: ChartTextRun,
  fallbackFontSize: number,
): { font: string; fontSize: number; color: string } {
  const titleSizePt = chart.titleFontSizeHpt != null
    && chart.titleFontSizeHpt >= 100
    && chart.titleFontSizeHpt <= 400_000
    ? chart.titleFontSizeHpt / 100
    : 14;
  const effectivePtToPx = fallbackFontSize / titleSizePt;
  const fontSize = chartTextFontSizePx(run.fontSizeHpt, effectivePtToPx) ?? fallbackFontSize;
  const titleFace = resolveThemeFontRef(chart, run.fontFace ?? chart.titleFontFace);
  const face = titleFace ? chartFaceWithFallback(titleFace, chart) : chartFallbackFontStack(chart);
  return {
    font: chartFontCss(
      fontSize,
      face,
      // DrawingML run `b` defaults to false when neither direct text nor an
      // effective numeric/linked title role owns the property. Keep the
      // historical bold fallback only for the public plain-title model, which
      // has no run-level provenance.
      run.bold ?? chart.titleFontBold ?? false,
      run.italic ?? chart.titleFontItalic ?? false,
    ),
    fontSize,
    color: run.colorPaintAuthored === true
      ? run.colorHidden === true || !run.color ? 'transparent' : `#${run.color}`
      : run.color
        ? `#${run.color}`
        : chart.titleFontPaintAuthored === true
          ? chart.titleFontColor ? `#${chart.titleFontColor}` : 'transparent'
          : chart.titleFontColor ? `#${chart.titleFontColor}` : '#333',
  };
}


/** Measure DrawingML title runs against the chart's finite title box. Explicit
 * newlines remain hard breaks; ordinary whitespace is the only automatic wrap
 * opportunity, matching DrawingML's default square text wrapping. */
function resolveChartTitleLines(
  ctx: CanvasRenderingContext2D,
  chart: ChartModel,
  maxWidth: number,
  fallbackFontSize: number,
): ResolvedTitleLine[] {
  const runs: ChartTextRun[] = chart.titleRichRuns?.length
    ? chart.titleRichRuns
    : chart.title ? [{ text: chart.title }] : [];
  const lines: ResolvedTitleLine[] = [{ pieces: [], width: 0, height: fallbackFontSize }];
  const pushLine = (): ResolvedTitleLine => {
    const line = { pieces: [], width: 0, height: fallbackFontSize } as ResolvedTitleLine;
    lines.push(line);
    return line;
  };
  let line = lines[0];
  for (const run of runs) {
    const style = chartTitleRunFont(chart, run, fallbackFontSize);
    for (const token of run.text.split(/(\n|[\t ]+)/).filter(part => part.length > 0)) {
      if (token === '\n') {
        line = pushLine();
        continue;
      }
      ctx.font = style.font;
      const width = ctx.measureText(token).width;
      const isSpace = /^[\t ]+$/.test(token);
      if (!isSpace && line.pieces.length > 0 && line.width + width > maxWidth) {
        line = pushLine();
      }
      if (isSpace && line.pieces.length === 0) continue;
      line.pieces.push({ text: token, width, font: style.font, fontPx: style.fontSize, color: style.color });
      line.width += width;
      line.height = Math.max(line.height, style.fontSize);
    }
  }
  return lines;
}


/** Line box of the current `ctx.font`, which is `fontPx` high. Measured at
 *  1000 px, because Chromium rounds a font box to whole pixels: up to 5 % of a
 *  10 pt line, which would leave out legend entries at some scales only. */
function fontBoxPx(ctx: CanvasRenderingContext2D, fontPx: number): { ascent: number; descent: number } {
  // Not by writing the old value back: skia-canvas reads `font` without italic.
  ctx.save();
  ctx.font = ctx.font.replace(/[\d.]+px/, '1000px');
  const box = ctx.measureText('0');
  ctx.restore();
  const known = box.fontBoundingBoxAscent + box.fontBoundingBoxDescent > 0;
  return {
    ascent: fontPx * (known ? box.fontBoundingBoxAscent / 1000 : SYNTHETIC_ASCENT_EM),
    descent: fontPx * (known ? box.fontBoundingBoxDescent / 1000 : SYNTHETIC_DESCENT_EM),
  };
}

/** Height of that box. */
export function fontLineBoxPx(ctx: CanvasRenderingContext2D, fontPx: number): number {
  const { ascent, descent } = fontBoxPx(ctx, fontPx);
  return ascent + descent;
}


/** Automatic title of a classic 2-D chart, in pt. ECMA-376 leaves it to the
 *  application. Measured in PDFs of Word, PowerPoint and Excel for Windows, which
 *  agree within 0.3 pt: 8 to 44 pt text in five fonts, charts 180 to 720 pt wide
 *  and 72 to 432 pt high, column, bar, line and pie charts, with and without a
 *  legend.
 *
 *  The band is `band` and the lines of the title high. The plot or the legend
 *  keeps the margin below it that it has at the edge of a chart without a title.
 *  The first line starts `top` below the chart edge. A line is the ascent,
 *  descent and line gap of its font; Canvas does not report the gap, so lines of
 *  a font that has one are too low here (Arial 0.03 em, Calibri 0.22 em).
 *
 *  Lines are centred on the chart, also beside a side legend, and break at 80 %
 *  of its width (bounds from the breaks at 14 and 24 pt: 75 and 83 %). */
const OFFICE_TITLE_PT = { top: 7.6, band: 9 } as const;
const OFFICE_TITLE_WIDTH_FRAC = 0.8;

/** Title band of the classic 2-D families, see {@link OFFICE_TITLE_PT}. ChartEx,
 *  surface and 3-D charts are unmeasured and keep the bands of layout.ts. */
export function officeTitleBand(
  ctx: CanvasRenderingContext2D, chart: ChartModel, w: number, h: number, ptToPx: number,
): MeasuredTitleBand {
  if (!chart.title && !chart.titlePresent) return { fontPx: 0, topPad: 0, bottomPad: 0, bandH: 0 };
  const fontPx = chartTitleFontPx(chart, h, ptToPx);
  ctx.save();
  // A plain title is painted unwrapped, see drawChartTitle.
  const lines = resolveChartTitleLines(
    ctx, chart, chart.titleRichRuns?.length ? Math.max(1, w * OFFICE_TITLE_WIDTH_FRAC) : Infinity, fontPx,
  );
  const empty = chartTitleRunFont(chart, { text: '' }, fontPx);
  let textH = 0;
  for (const line of lines) {
    const runs = new Map(line.pieces.map(piece => [piece.font, piece.fontPx]));
    if (runs.size === 0) runs.set(empty.font, fontPx);
    line.ascent = 0;
    let descent = 0;
    for (const [font, size] of runs) {
      ctx.font = font;
      const box = fontBoxPx(ctx, size);
      line.ascent = Math.max(line.ascent, box.ascent);
      descent = Math.max(descent, box.descent);
    }
    line.height = line.ascent + descent;
    textH += line.height;
  }
  ctx.restore();
  const topPad = OFFICE_TITLE_PT.top * ptToPx;
  const bandH = OFFICE_TITLE_PT.band * ptToPx + textH;
  return { fontPx, topPad, bottomPad: bandH - topPad - textH, bandH, lines };
}


export function measuredCartesianTitleBand(
  ctx: CanvasRenderingContext2D,
  chart: ChartModel,
  w: number,
  h: number,
  ptToPx: number,
): ChartTitleBand {
  const base = cartesianTitleBand(chart, h, ptToPx);
  if (base.bandH === 0) return base;
  if (!chart.titleRichRuns?.length) return base;
  const previousFont = ctx.font;
  const lines = resolveChartTitleLines(ctx, chart, Math.max(1, w), base.fontPx);
  ctx.font = previousFont;
  const textHeight = lines.reduce((sum, line) => sum + line.height, 0);
  return {
    ...base,
    bandH: base.topPad + textHeight + base.bottomPad,
  };
}


function drawChartTitle(
  ctx: CanvasRenderingContext2D,
  chart: ChartModel,
  x: number, y: number, w: number, fontSize: number,
  /** Lines in the line boxes of their fonts, from {@link officeTitleBand}. */
  officeLines?: readonly ResolvedTitleLine[],
): void {
  if (!chart.title) return;
  const titleBox = effectiveLinkedLabelBox(
    chart,
    chart.titleStyle ? { style: chart.titleStyle } : undefined,
    chart.chartStyleRoles?.title,
    rawLinkedChartStyleRole(chart, 'title'),
    true,
  );
  const titlePtToPx = fontSize / Math.max(1, (chart.titleFontSizeHpt ?? 1_400) / 100);
  // Preserve the established single-fillText path for callers/models without
  // formatted DrawingML runs. Besides avoiding unnecessary tokenization, this
  // keeps the public Canvas contract (center-aligned title anchor) unchanged.
  if (!chart.titleRichRuns?.length) {
    const titleFace = resolveThemeFontRef(chart, chart.titleFontFace);
    const face = titleFace
      ? chartFaceWithFallback(titleFace, chart)
      : chartFallbackFontStack(chart);
    ctx.font = chartFontCss(
      fontSize,
      face,
      chart.titleFontBold ?? true,
      chart.titleFontItalic ?? false,
    );
    ctx.fillStyle = chart.titleFontColor ? `#${chart.titleFontColor}` : '#333';
    ctx.textAlign = 'center';
    const measuredWidth = Math.min(w, measureAuthoredTextWidth(ctx, chart.title));
    if (officeLines) {
      ctx.textBaseline = 'alphabetic';
      const { height, ascent = 0 } = officeLines[0];
      paintChartLabelBox(ctx, titleBox, titleFrameRect({
        x: x + (w - measuredWidth) / 2, y, w: measuredWidth, h: height * officeLines.length,
      }, 0, titlePtToPx), titlePtToPx);
      fillAuthoredTextDownward(ctx, chart.title, x + w / 2, y + ascent, height);
      return;
    }
    ctx.textBaseline = 'top';
    // Authored breaks stack lines one font size apart (the rich-title line
    // pitch) below the first; the band reserved them (`withPlainTitleBreaks`).
    paintChartLabelBox(ctx, titleBox, titleFrameRect({
      x: x + (w - measuredWidth) / 2,
      y,
      w: measuredWidth,
      h: fontSize + titleExtraLinesPx(chart.title, fontSize),
    }, fontSize, titlePtToPx), titlePtToPx);
    fillAuthoredText(ctx, chart.title, x + w / 2, y, fontSize);
    return;
  }
  ctx.save();
  const lines = officeLines ?? resolveChartTitleLines(ctx, chart, Math.max(1, w), fontSize);
  const boxWidth = Math.min(w, Math.max(...lines.map(line => line.width), 0));
  const boxHeight = lines.reduce((sum, line) => sum + line.height, 0);
  paintChartLabelBox(ctx, titleBox, titleFrameRect({
    x: x + (w - boxWidth) / 2,
    y,
    w: boxWidth,
    h: boxHeight,
  }, officeLines ? 0 : Math.max(...lines.map(line => line.height), fontSize), titlePtToPx), titlePtToPx);
  ctx.textAlign = 'left';
  ctx.textBaseline = officeLines ? 'alphabetic' : 'top';
  let lineY = y;
  for (const line of lines) {
    let pieceX = x + (w - line.width) / 2;
    for (const piece of line.pieces) {
      ctx.font = piece.font;
      ctx.fillStyle = piece.color;
      ctx.fillText(piece.text, pieceX, lineY + (line.ascent ?? 0));
      pieceX += piece.width;
    }
    lineY += line.height;
  }
  ctx.restore();
}


/** Draw the title at its authored manual-layout position. Office ignores w/h
 * for title descendants and fits the box to text (MS-OI29500 §2.1.1573), while
 * x/y still use the shared factor/edge rules. */
export function drawChartTitleForLayout(
  ctx: CanvasRenderingContext2D,
  chart: ChartModel,
  x: number, y: number, w: number, h: number,
  defaultY: number,
  fontSize: number,
  officeLines?: readonly ResolvedTitleLine[],
): void {
  if (!chart.title) return;
  const ml = chart.titleManualLayout;
  if (ml) {
    const titleFace = resolveThemeFontRef(chart, chart.titleFontFace);
    const face = titleFace ? chartFaceWithFallback(titleFace, chart) : chartFallbackFontStack(chart);
    ctx.font = chartFontCss(
      fontSize,
      face,
      chart.titleFontBold ?? true,
      chart.titleFontItalic ?? false,
    );
    const lines = officeLines ?? resolveChartTitleLines(ctx, chart, Math.max(1, w), fontSize);
    const autoWidth = Math.min(w, Math.max(...lines.map(line => line.width), 0));
    const automatic = {
      x: x + (w - autoWidth) / 2,
      y: defaultY,
      w: autoWidth,
      h: officeLines?.reduce((sum, line) => sum + line.height, 0)
        ?? fontSize + (chart.titleRichRuns?.length ? 0 : titleExtraLinesPx(chart.title, fontSize)),
    };
    const resolved = resolveManualLayoutRect(
      { ...ml, w: undefined, h: undefined },
      { x, y, w, h },
      automatic,
    );
    if (resolved) {
      drawChartTitle(ctx, chart, resolved.x, resolved.y, resolved.w, fontSize, officeLines);
      return;
    }
  }
  drawChartTitle(ctx, chart, x, defaultY, w, fontSize, officeLines);
}
