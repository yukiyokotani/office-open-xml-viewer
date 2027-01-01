// Classic chart title helpers.
import type { ChartModel, ChartTextRun } from '../../types/chart';
import { chartTextFontSizePx, chartTitleFontPx, chartTitleSizeHpt, resolveManualLayoutRect } from '../layout.js';
import type { ChartTitleBand } from '../layout.js';
import { rawLinkedChartStyleRole } from '../effective-style.js';
import { paintChartLabelBox, titleFrameRect } from '../label-box.js';
import { chartFallbackFontStack, chartFaceWithFallback, chartFontCss, resolveThemeFontRef, textLineBox } from './fonts.js';
import { effectiveLinkedLabelBox } from './style-roles.js';
import { measureDrawingMlAdvance } from '../../drawingml-text/measure.js';


export interface ResolvedTitlePiece {
  text: string;
  width: number;
  font: string;
  fontPx: number;
  color: string;
  /** Set where the run has letter spacing, in px. */
  letterSpacingPx?: number;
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
): { font: string; fontSize: number; color: string; letterSpacingPx: number } {
  const titleSizePt = chartTextFontSizePx(chartTitleSizeHpt(chart, 'title'), 1) ?? 14;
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
    letterSpacingPx: (run.letterSpacing ?? 0) * effectivePtToPx,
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
      const letterSpacingPx = style.letterSpacingPx;
      // The spacing follows every character, the last one of a line too.
      const width = letterSpacingPx
        ? measureDrawingMlAdvance(ctx, token, letterSpacingPx) + letterSpacingPx
        : ctx.measureText(token).width;
      const isSpace = /^[\t ]+$/.test(token);
      if (!isSpace && line.pieces.length > 0 && line.width + width > maxWidth) {
        // The space at the break belongs to neither line.
        while (/^[\t ]/.test(line.pieces[line.pieces.length - 1]?.text ?? '')) line.width -= line.pieces.pop()!.width;
        line = pushLine();
      }
      if (isSpace && line.pieces.length === 0) continue;
      line.pieces.push({
        text: token, width, font: style.font, fontPx: style.fontSize, color: style.color,
        ...(letterSpacingPx ? { letterSpacingPx } : {}),
      });
      line.width += width;
      line.height = Math.max(line.height, style.fontSize);
    }
  }
  return lines;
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

/** Title of a ChartEx chart, in pt, like {@link OFFICE_TITLE_PT}. Measured in PDFs
 *  of Word, PowerPoint and Excel: 8 to 18.6 pt text in four fonts, charts 213 to
 *  828 pt wide and 108 to 427 pt high, all kinds, with and without a top legend.
 *  Nothing depends on the size of the chart. The first line starts 4.5 (8 pt) to
 *  6.3 pt (18.6 pt) below the edge, the plot 3 to 4 pt below the last line. */
const CHART_EX_TITLE_PT = { top: 5, band: 8 } as const;

/** Title band of all charts but ChartEx, see {@link OFFICE_TITLE_PT}. The
 *  titles of surface and 3-D charts stand at the same place (Word, PowerPoint and
 *  Excel PDFs, 6 to 18 pt text). */
export function officeTitleBand(
  ctx: CanvasRenderingContext2D, chart: ChartModel, w: number, h: number, ptToPx: number,
): MeasuredTitleBand {
  return lineBoxTitleBand(ctx, chart, w * OFFICE_TITLE_WIDTH_FRAC, h, ptToPx, OFFICE_TITLE_PT);
}

/** Title band of ChartEx charts, see {@link CHART_EX_TITLE_PT}. The title breaks
 *  at the chart width; the PDFs have none that is longer. */
export function chartExTitleBand(
  ctx: CanvasRenderingContext2D, chart: ChartModel, w: number, h: number, ptToPx: number,
): MeasuredTitleBand {
  return lineBoxTitleBand(ctx, chart, w, h, ptToPx, CHART_EX_TITLE_PT);
}

function lineBoxTitleBand(
  ctx: CanvasRenderingContext2D, chart: ChartModel, maxWidth: number, h: number, ptToPx: number,
  pt: { top: number; band: number },
): MeasuredTitleBand {
  if (!chart.title && !chart.titlePresent) return { fontPx: 0, topPad: 0, bottomPad: 0, bandH: 0 };
  const fontPx = chartTitleFontPx(chart, h, ptToPx);
  ctx.save();
  // Bold is the default of a plain title, see drawChartTitle.
  if (!chart.titleRichRuns?.length) chart = { ...chart, titleFontBold: chart.titleFontBold ?? true };
  const lines = resolveChartTitleLines(ctx, chart, Math.max(1, maxWidth), fontPx);
  const empty = chartTitleRunFont(chart, { text: '' }, fontPx);
  let textH = 0;
  for (const line of lines) {
    const runs = new Map(line.pieces.map(piece => [piece.font, piece.fontPx]));
    if (runs.size === 0) runs.set(empty.font, fontPx);
    line.ascent = 0;
    let descent = 0;
    for (const [font, size] of runs) {
      const box = textLineBox(ctx, font);
      line.ascent = Math.max(line.ascent, box.ascent * size);
      descent = Math.max(descent, (box.height - box.ascent) * size);
    }
    line.height = line.ascent + descent;
    textH += line.height;
  }
  ctx.restore();
  const topPad = pt.top * ptToPx;
  const bandH = pt.band * ptToPx + textH;
  return { fontPx, topPad, bottomPad: bandH - topPad - textH, bandH, lines };
}


function chartTitlePtToPx(chart: ChartModel, fontPx: number): number {
  return fontPx / Math.max(1, (chartTitleSizeHpt(chart, 'title') ?? 1_400) / 100);
}


function drawChartTitle(
  ctx: CanvasRenderingContext2D,
  chart: ChartModel,
  x: number, y: number, w: number, fontSize: number,
  lines: readonly ResolvedTitleLine[],
): void {
  if (!chart.title) return;
  const titleBox = effectiveLinkedLabelBox(
    chart,
    chart.titleStyle ? { style: chart.titleStyle } : undefined,
    chart.chartStyleRoles?.title,
    rawLinkedChartStyleRole(chart, 'title'),
    true,
  );
  const titlePtToPx = chartTitlePtToPx(chart, fontSize);
  const plain = !chart.titleRichRuns?.length;
  ctx.save();
  const boxWidth = Math.min(w, Math.max(...lines.map(line => line.width), 0));
  const boxHeight = lines.reduce((sum, line) => sum + line.height, 0);
  paintChartLabelBox(ctx, titleBox, titleFrameRect({
    x: x + (w - boxWidth) / 2,
    y,
    w: boxWidth,
    h: boxHeight,
  }, 0, titlePtToPx), titlePtToPx);
  ctx.textAlign = plain ? 'center' : 'left';
  ctx.textBaseline = 'alphabetic';
  let lineY = y;
  for (const line of lines) {
    if (plain && line.pieces.length > 0) {
      ctx.font = line.pieces[0].font;
      ctx.fillStyle = line.pieces[0].color;
      ctx.fillText(line.pieces.map(piece => piece.text).join('').trimEnd(), x + w / 2, lineY + (line.ascent ?? 0));
      lineY += line.height;
      continue;
    }
    let pieceX = x + (w - line.width) / 2;
    for (const piece of line.pieces) {
      ctx.font = piece.font;
      ctx.fillStyle = piece.color;
      if (piece.letterSpacingPx) ctx.letterSpacing = `${piece.letterSpacingPx}px`;
      ctx.fillText(piece.text, pieceX, lineY + (line.ascent ?? 0));
      if (piece.letterSpacingPx) ctx.letterSpacing = '0px';
      pieceX += piece.width;
    }
    lineY += line.height;
  }
  ctx.restore();
}


/** Draw the title at its authored manual-layout position. Office ignores w/h
 * for title descendants and fits the box to text (MS-OI29500 §2.1.1573), while
 * x/y still use the shared factor/edge rules. They name the corner of the frame
 * around the text ({@link titleFrameRect}): PDFs of Excel (6 pt, 14 pt text),
 * Word and PowerPoint (14 pt). */
export function drawChartTitleForLayout(
  ctx: CanvasRenderingContext2D,
  chart: ChartModel,
  x: number, y: number, w: number, h: number,
  defaultY: number,
  fontSize: number,
  /** Lines in the line boxes of their fonts, from the title bands above. */
  lines: readonly ResolvedTitleLine[] | undefined,
): void {
  if (!chart.title || !lines) return;
  const ml = chart.titleManualLayout;
  if (ml) {
    const autoWidth = Math.min(w, Math.max(...lines.map(line => line.width), 0));
    const automatic = titleFrameRect({
      x: x + (w - autoWidth) / 2,
      y: defaultY,
      w: autoWidth,
      h: lines.reduce((sum, line) => sum + line.height, 0),
    }, 0, chartTitlePtToPx(chart, fontSize));
    const resolved = resolveManualLayoutRect(
      { ...ml, w: undefined, h: undefined },
      { x, y, w, h },
      automatic,
    );
    if (resolved) {
      const inset = (automatic.w - autoWidth) / 2;
      const top = defaultY - automatic.y;
      drawChartTitle(ctx, chart, resolved.x + inset, resolved.y + top, autoWidth, fontSize, lines);
      return;
    }
  }
  drawChartTitle(ctx, chart, x, defaultY, w, fontSize, lines);
}
