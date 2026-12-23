// Classic chart trendline helpers.
import type { ChartModel, ChartRect, ChartSeries, ChartTextRun, ChartTrendline } from '../../types/chart';
import { formatChartVal, formatChartValLabel, joinLabelText } from '../chart-number-format.js';
import type { ChartLabelSource, ChartLabelText } from '../chart-number-format.js';
import type { DateCategoryAxisPlan } from '../date-axis.js';
import { fitTrendline, fitTrendlineCurve, linearTrendlineStats, type TrendlineCurve } from '../axis-scale.js';
import { chartTextFontSizePx } from '../layout.js';
import { paintRichDataLabelBlock, resolveRichDataLabelBlock } from '../rich-data-label.js';
import { dataLabelInsets, fitStyledDataLabelLines, rotatedDataLabelSize } from '../data-label-style.js';
import type { DataLabelTextStyle } from '../data-label-style.js';
import { placeTrendlineLabel } from '../trendline-label.js';
import { paintChartLabelBox } from '../label-box.js';
import { elideToWidth } from '../text-elide.js';
import { axisLineWidthPx } from '../axis-style.js';
import { chartVariesColorsByPoint, legendIsCategoryDriven } from '../legend-entry-plan.js';
import { chartFontCss, chartFontFamily } from './fonts.js';
import { dashPatternForPreset, paintWithin } from './geometry.js';


export interface TrendlineLabelContext {
  chart: ChartModel;
  chartRect: ChartRect;
  plotRect: ChartRect;
  automaticAnchor?: { x: number; y: number };
  shapeRotationDeg?: number;
}


/** From the text of an automatic label to the end of its line (7 and 12 pt text),
 * and to the top of the plot (7 pt only): the same in the Excel, Word and
 * PowerPoint controls chart-2332-trendlabels. */
const LABEL_MARGIN_PT = { x: 9, y: 7.5 };

/** What a label says about a fitted line: a line is a polynomial of order 1. */
type TrendlineFit = Pick<TrendlineCurve, 'coefficients' | 'rSquared' | 'minX' | 'maxX'>;

/** A coefficient in Office's General format of a trendline label: up to five
 * digits, a leading 0 included, and one digit with an exponent outside 0.0001 to
 * 999999 (PowerPoint control chart-2332-trend3 has 0.1107, 592593, 3E+06 and
 * 6E-07; the exact limits are inferred). */
function trendlineNumber(raw: number, formatCode: string | null | undefined, regionalFormat?: string): ChartLabelSource {
  if (Number.isNaN(raw)) return '#N/A';
  if (formatCode && formatCode.trim().toLowerCase() !== 'general') {
    return formatChartValLabel(raw, formatCode, undefined, undefined, regionalFormat);
  }
  // The rounding of the fit must not decide between two formats.
  const value = Number(raw.toPrecision(10));
  const size = Math.abs(value);
  if (size > 0 && (size < 1e-4 || size >= 999_999.5)) {
    const [digit, exponent] = value.toExponential(0).split('e');
    return `${digit}E${exponent[0]}${exponent.slice(1).padStart(2, '0')}`;
  }
  const digits = Math.max(0, 5 - Math.trunc(size).toString().length);
  // Shifted as text, so that 0.00015 rounds up.
  const rounded = Number(`${Math.round(Number(`${size}e${digits}`))}e-${digits}`);
  return formatChartVal(value < 0 ? -rounded : rounded, regionalFormat);
}

/** The lines of a generated label, worded like Office's (PowerPoint control
 * chart-2332-trend3): factors of one and added zeros are left out. The parts of
 * `raised` are exponents. */
function trendlineLabelLines(
  tl: ChartTrendline, { coefficients, rSquared, minX, maxX }: TrendlineFit,
  formatCode: string | null | undefined, regionalFormat?: string,
): Array<Array<{ text: ChartLabelText; raised?: boolean }>> {
  const number = (value: number): ChartLabelSource => trendlineNumber(value, formatCode, regionalFormat);
  const factor = (value: number, name: string): ChartLabelText => joinLabelText([
    value < 0 ? '-' : '', Math.abs(Math.abs(value) - 1) < 1e-12 ? '' : number(Math.abs(value)), name,
  ]);
  const lines: ReturnType<typeof trendlineLabelLines> = [];
  if (tl.dispEq) {
    const [constant, rate] = coefficients;
    const line: typeof lines[number] = [{ text: joinLabelText(['y = ']) }];
    lines.push(line);
    if (tl.trendlineType === 'exp') {
      line.push({ text: factor(constant, 'e') }, { text: factor(rate, 'x'), raised: true });
    } else if (tl.trendlineType === 'power') {
      line.push({ text: factor(constant, 'x') }, { text: joinLabelText([number(rate)]), raised: true });
    } else {
      const log = tl.trendlineType === 'log';
      // A term is zero where it adds nothing but rounding to the points: beside
      // years or dates, a small factor of a high power is not.
      const reach = log ? 1 : Math.max(Math.abs(minX), Math.abs(maxX));
      const sizes = coefficients.map((value, power) => Math.abs(value) * reach ** power);
      const largest = Math.max(...sizes);
      for (let power = coefficients.length - 1; power >= 0; power--) {
        const value = coefficients[power];
        const started = line.length > 1;
        if (sizes[power] <= largest * 1e-12 && (power > 0 || started)) continue;
        const term = started ? Math.abs(value) : value;
        line.push({ text: joinLabelText([
          started ? value < 0 ? ' - ' : ' + ' : '',
          power === 0 ? number(term) : factor(term, log ? 'ln(x)' : 'x'),
        ]) });
        if (power > 1) line.push({ text: joinLabelText([String(power)]), raised: true });
      }
    }
  }
  if (tl.dispRSqr) lines.push([{ text: joinLabelText(['R² = ', number(rSquared)]) }]);
  return lines;
}


function drawTrendlineLabel(
  ctx: CanvasRenderingContext2D,
  tl: ChartTrendline,
  fit: TrendlineFit | null,
  ptToPx: number,
  labelContext?: TrendlineLabelContext,
  sourceFormatCode?: string | null,
): void {
  if (!labelContext) return;
  const generated = !tl.labelText && fit ? trendlineLabelLines(
    tl, fit, tl.labelFormatSourceLinked === true ? sourceFormatCode : tl.labelFormatCode,
    labelContext.chart.regionalFormat,
  ) : [];
  const labelLines = tl.labelText ? tl.labelText.split(/\r?\n/).map(line => joinLabelText([line]))
    : generated.map(line => joinLabelText(line.map(part => part.text)));
  if (labelLines.length === 0) return;
  const lines = labelLines.map(line => line.text);
  const { chart, chartRect, plotRect } = labelContext;
  const fontPx = chartTextFontSizePx(tl.labelFontSizeHpt, ptToPx)
    ?? chartTextFontSizePx(chart.dataLabelFontSizeHpt, ptToPx)
    ?? 10 * ptToPx;
  const face = chartFontFamily(chart, tl.labelFontFace ?? chart.dataLabelFontFace, 'minor');
  const bold = tl.labelFontBold ?? chart.dataLabelFontBold ?? false;
  const italic = tl.labelFontItalic ?? false;
  ctx.font = chartFontCss(fontPx, face, bold, italic);
  const lineHeight = fontPx * 1.2;
  const color = tl.labelFontColor ?? chart.dataLabelFontColor;
  // Raised text has two thirds of the size and, top-aligned, stands as high as
  // Office's (PowerPoint control chart-2332-trend3).
  const runs = tl.labelRichRuns?.length ? tl.labelRichRuns
    : generated.some(line => line.some(part => part.raised)) ? generated.flatMap((line, index): ChartTextRun[] => [
      ...(index > 0 ? [{ text: '\n' }] : []),
      ...line.map(part => ({
        text: part.text.text, ...(part.raised ? { fontSizeHpt: fontPx / ptToPx * 200 / 3 } : {}),
      })),
    ]) : null;
  const rich = runs?.length
      ? resolveRichDataLabelBlock(ctx, {
        runs,
        ptToPx,
        fontFamily: face,
        fallbackBold: bold,
        fallbackItalic: italic,
        fallbackBaseline: tl.labelFontBaseline ?? undefined,
        fallbackColorHidden: tl.labelFontPaintAuthored === true
          && (tl.labelFontHidden === true || tl.labelFontColor == null),
        fontFamilyForFace: runFace => chartFontFamily(chart, runFace, 'minor'),
      }, fontPx, color ? `#${color}` : '#595959')
    : null;
  const naturalTextWidth = rich?.width
    ?? Math.max(...lines.map(line => ctx.measureText(line).width));
  const textStyle: DataLabelTextStyle = {
    fontColor: tl.labelFontColor ?? undefined,
    fontItalic: italic,
    fontPaintAuthored: tl.labelFontPaintAuthored ?? undefined,
    fontHidden: tl.labelFontHidden ?? undefined,
    fontLanguage: tl.labelFontLanguage ?? undefined,
    fontBaseline: tl.labelFontBaseline ?? undefined,
    textRotation: tl.labelTextRotation ?? undefined,
    textWrap: tl.labelTextWrap ?? undefined,
    textVerticalAnchor: tl.labelTextVerticalAnchor ?? undefined,
    textVerticalMode: tl.labelTextVerticalMode ?? undefined,
    textLInsEmu: tl.labelTextLInsEmu ?? undefined,
    textTInsEmu: tl.labelTextTInsEmu ?? undefined,
    textRInsEmu: tl.labelTextRInsEmu ?? undefined,
    textBInsEmu: tl.labelTextBInsEmu ?? undefined,
    textBodyAuthored: tl.labelTextBodyAuthored ?? undefined,
  };
  const insets = dataLabelInsets(textStyle, ptToPx);
  const naturalWidth = naturalTextWidth + insets.left + insets.right;
  const naturalHeight = (rich?.height ?? lines.length * lineHeight)
    + insets.top + insets.bottom;
  const rotated = rotatedDataLabelSize(
    naturalWidth, naturalHeight,
    tl.labelTextRotation ?? undefined,
    tl.labelTextVerticalMode ?? undefined,
  );
  const placement = placeTrendlineLabel(
    chartRect,
    plotRect,
    rotated.w,
    rotated.h,
    fontPx,
    tl.labelManualLayout,
    labelContext.automaticAnchor,
    { right: LABEL_MARGIN_PT.x * ptToPx - insets.right, y: LABEL_MARGIN_PT.y * ptToPx - insets.top },
  );
  if (!placement) return;
  // Raised text is not wrapped: a longer equation starts at the edge of the chart
  // (no control has one).
  if (rich && placement.automatic) placement.w = Math.max(placement.w, rotated.w);

  ctx.save();
  const centerX = placement.x + placement.w / 2;
  const centerY = placement.y + placement.h / 2;
  const hasTextBody = tl.labelTextBodyAuthored === true
    || tl.labelTextRotation != null
    || tl.labelTextWrap != null
    || tl.labelTextVerticalAnchor != null
    || tl.labelTextVerticalMode != null
    || tl.labelTextLInsEmu != null
    || tl.labelTextTInsEmu != null
    || tl.labelTextRInsEmu != null
    || tl.labelTextBInsEmu != null;
  // `manualLayout` sizes the authored label shape. Automatic labels are sized
  // from measured text. `bodyPr@rot` rotates text inside that shape, not the
  // shape paint itself (ECMA-376 §20.1.10.83/§21.2.2.216).
  const boxRect = placement.automatic
    ? {
        x: centerX - naturalWidth / 2,
        y: centerY - naturalHeight / 2,
        w: naturalWidth,
        h: naturalHeight,
      }
    : { x: placement.x, y: placement.y, w: placement.w, h: placement.h };
  // chartStyleRoleTrendlineLabel materializes the effective box before paint.
  // Reapplying the linked role here would reinterpret an already-resolved
  // fail-closed paint as a fresh direct noFill and could revive the fallback.
  const labelBox = tl.labelBox;
  paintChartLabelBox(
    ctx,
    labelBox,
    boxRect,
    ptToPx,
    labelContext.shapeRotationDeg ?? 0,
  );
  const alignment = tl.labelTextAlign ?? (generated.length > 0 ? 'ctr' : undefined);
  ctx.textAlign = alignment === 'r' ? 'right' : alignment === 'ctr' ? 'center' : 'left';
  ctx.textBaseline = 'top';
  ctx.fillStyle = color ? `#${color}` : '#595959';
  const maxTextWidth = Math.max(0, boxRect.w - insets.left - insets.right);
  const maxTextHeight = Math.max(0, boxRect.h - insets.top - insets.bottom);
  const usesNaturalSize = placement.automatic
    || (tl.labelManualLayout?.w == null && tl.labelManualLayout?.h == null);
  const naturalBlockFits = usesNaturalSize
    && rotated.radians === 0
    && placement.w === rotated.w
    && placement.h === rotated.h
    && (tl.labelTextWrap == null || tl.labelTextWrap === 'none'
      || (!tl.labelText && tl.labelTextWrap === 'square'));
  // CT_ManualLayout allows x/y without w/h, so a manually positioned box can
  // also have the exact measured size. Preserve those lines directly: removing
  // insets can round an exact width or height down and trigger elision or clipping.
  const displayLines = rich ? [] : hasTextBody && !naturalBlockFits
    ? fitStyledDataLabelLines(
        joinLabelText(labelLines.flatMap((line, index) => index === 0 ? [line] : ['\n', line])),
        maxTextWidth, maxTextHeight, lineHeight,
        value => ctx.measureText(value).width, textStyle,
      )
    : lines;
  if (!rich && displayLines.length === 0) {
    ctx.restore();
    return;
  }
  const textX = !hasTextBody
    ? (ctx.textAlign === 'right'
      ? placement.x + placement.w
      : ctx.textAlign === 'center' ? placement.x + placement.w / 2 : placement.x)
    : ctx.textAlign === 'right'
    ? boxRect.x + boxRect.w - insets.right
    : ctx.textAlign === 'center'
      ? boxRect.x + (boxRect.w + insets.left - insets.right) / 2
      : boxRect.x + insets.left;
  const baselineShift = (tl.labelFontBaseline ?? 0) * fontPx;
  const textTop = !hasTextBody
    ? placement.y
    : tl.labelTextVerticalAnchor === 'b'
    ? boxRect.y + boxRect.h - insets.bottom - (rich?.height ?? displayLines.length * lineHeight)
    : tl.labelTextVerticalAnchor === 'ctr'
      ? boxRect.y
        + (boxRect.h - (rich?.height ?? displayLines.length * lineHeight)
          + insets.top - insets.bottom) / 2
      : boxRect.y + insets.top;
  const completeLines = placement.automatic || naturalBlockFits
    ? displayLines.length
    : Math.min(displayLines.length, Math.floor(maxTextHeight / lineHeight));
  if (rotated.radians !== 0) {
    ctx.translate(centerX, centerY);
    ctx.rotate(rotated.radians);
    ctx.translate(-centerX, -centerY);
  }
  if (rich) {
    paintRichDataLabelBlock(
      ctx, rich, textX, textTop, ctx.textAlign, 'top',
      Math.max(rich.width, maxTextWidth),
    );
  } else if (!(tl.labelFontPaintAuthored === true
    && (tl.labelFontHidden === true || tl.labelFontColor == null))) {
    for (let index = 0; index < completeLines; index++) {
      ctx.fillText(
        naturalBlockFits || (hasTextBody && textStyle.textWrap === 'none')
          ? displayLines[index]
          : elideToWidth(ctx, displayLines[index], Math.max(0, maxTextWidth || naturalTextWidth)),
        textX,
        textTop + index * lineHeight - baselineShift,
      );
    }
  }
  ctx.restore();
}


/** The x values of a series' points and where they stand. */
export interface TrendlineAxis {
  /** 1, 2, 3 … when omitted: the numbers of the categories. */
  xs?: readonly (number | null)[];
  /** The x values that the line spans before its periods. */
  range?: readonly [number, number];
  toX: (x: number) => number;
  /** The x values of the equation where they differ from `xs`. */
  equationXs?: readonly number[];
  /** The order of the points for a moving average. */
  order?: readonly number[];
}

/** Categories count from 1, dates by their base units. The line spans all of
 * them, also those without a value (PowerPoint control exports of a blank first
 * and last value and of dates with gaps). The equation of a date axis counts in
 * serial dates, also for months. An exponential line fitted against serials
 * underflows in PowerPoint, which then draws none; here it is drawn. */
export function categoryTrendlineAxis(
  count: number,
  toX: (index: number) => number,
  datePlan?: DateCategoryAxisPlan | null,
  fromFraction?: (fraction: number) => number,
): TrendlineAxis {
  return datePlan && fromFraction ? {
    xs: datePlan.units,
    range: [1, Math.max(...datePlan.units)],
    toX: x => fromFraction(datePlan.unitFraction(x)),
    equationXs: datePlan.equationXs,
    order: datePlan.order,
  } : { range: [1, count], toX: x => toX(x - 1) };
}

function labelFit(tl: ChartTrendline, xs: readonly number[], ys: readonly number[]): TrendlineFit | null {
  let fit: TrendlineFit | null;
  if (tl.trendlineType === 'linear') {
    const stats = linearTrendlineStats(xs, ys, tl.intercept);
    fit = stats && {
      coefficients: [stats.intercept, stats.slope], rSquared: stats.rSquared, minX: Math.min(...xs), maxX: Math.max(...xs),
    };
  } else fit = fitTrendlineCurve(xs, ys, tl.trendlineType, tl.order, tl.intercept);
  return fit?.coefficients.every(Number.isFinite) ? fit : null;
}

/** Draw a series' `<c:trendline>` regression lines (ECMA-376 §21.2.2.211).
 *  Each trendline is fitted over the series' non-null `(categoryIndex, value)`
 *  points via {@link fitTrendline} and stroked through the chart's
 *  `toX` (category-index → pixel) and `toY` (value → pixel) maps. `forward` /
 *  `backward` extend the linear fit past the data ends by that many category
 *  units. Nonlinear types are sampled by the same bounded fitter. `seriesColor`
 *  is the fallback stroke when the trendline declares no
 *  `<a:ln>` color. Byte-stable no-op for series with no trendline. */
export function drawSeriesTrendlines(
  ctx: CanvasRenderingContext2D,
  s: ChartSeries,
  seriesColor: string,
  axis: TrendlineAxis,
  toY: (v: number) => number,
  ptToPx: number,
  labelContext?: TrendlineLabelContext,
  mapPoint?: (categoryValue: number, seriesValue: number) => { x: number; y: number },
): void {
  const tls = s.trendLines;
  if (!tls || tls.length === 0) return;
  // Collect the fittable (index, value) points once.
  const xs: number[] = []; const ys: number[] = []; const equationXs: number[] = [];
  // A blank that the chart plots as zero counts as zero (PowerPoint control
  // export of a line; the other category charts are inferred).
  const blank = axis.range && labelContext?.chart.dispBlanksAs === 'zero' ? 0 : null;
  // The order covers all categories; a series may have fewer values.
  const order = axis.order?.filter(index => index < s.values.length);
  for (let at = 0; at < s.values.length; at++) {
    const i = order?.[at] ?? at;
    const v = s.values[i] ?? blank;
    const x = axis.xs ? axis.xs[i] : i + 1;
    if (v != null && x != null && Number.isFinite(v) && Number.isFinite(x)
      && x <= (axis.range?.[1] ?? x)) {
      xs.push(x);
      equationXs.push(axis.equationXs?.[i] ?? x);
      ys.push(v);
    }
  }
  if (xs.length < 2) return;
  const prevDash = ctx.getLineDash ? ctx.getLineDash() : [];
  for (const tl of tls) {
    const fit = fitTrendline(xs, ys, tl.trendlineType, {
      period: tl.period,
      order: tl.order,
      intercept: tl.intercept,
      forward: tl.forward,
      backward: tl.backward,
      range: axis.range,
    });
    if (fit.xs.length < 2) continue;
    if (![...fit.xs, ...fit.ys].every(Number.isFinite)) continue;
    // For a linear fit, forward/backward extend the two endpoints along the
    // fitted slope (in category-index units).
    let fxs = fit.xs; let fys = fit.ys;
    if (tl.trendlineType === 'linear') {
      const m = (fit.ys[1] - fit.ys[0]) / ((fit.xs[1] - fit.xs[0]) || 1);
      const bwd = tl.backward ?? 0; const fwd = tl.forward ?? 0;
      const x0 = fit.xs[0] - bwd; const x1 = fit.xs[1] + fwd;
      fxs = [x0, x1];
      fys = [fit.ys[0] - m * bwd, fit.ys[1] + m * fwd];
    }
    if (![...fxs, ...fys].every(Number.isFinite)) continue;
    const mapped = fxs.map((x, index) => mapPoint
      ? mapPoint(x, fys[index])
      : ({ x: axis.toX(x), y: toY(fys[index]) }));
    if (!mapped.every(point => Number.isFinite(point.x) && Number.isFinite(point.y))) continue;
  if (!tl.lineHidden && (tl.linePaintAuthored !== true || tl.lineColor != null)) {
      const stroke = (): void => {
        ctx.strokeStyle = tl.lineColor ? `#${tl.lineColor}` : seriesColor;
        ctx.lineWidth = tl.lineWidthEmu ? axisLineWidthPx(tl.lineWidthEmu, ptToPx) : 1.5;
        // DrawingML line presets are authored paint; omission means solid.
        ctx.setLineDash(dashPatternForPreset(tl.lineDash ?? undefined, ctx.lineWidth));
        ctx.beginPath();
        for (let i = 0; i < mapped.length; i++) {
          const { x: px, y: py } = mapped[i];
          if (i === 0) ctx.moveTo(px, py); else ctx.lineTo(px, py);
        }
        ctx.stroke();
      };
      if (labelContext) paintWithin(ctx, labelContext.plotRect, stroke); else stroke();
    }
    drawTrendlineLabel(ctx, tl, tl.dispEq || tl.dispRSqr ? labelFit(tl, equationXs, ys) : null, ptToPx, labelContext ? {
      ...labelContext,
      automaticAnchor: mapped.at(-1),
    } : undefined, s.valFormatCode);
  }
  ctx.setLineDash(prevDash);
}


/** Office adds every visible trendline to a series-driven legend. The legend
 * entry is a line key whose authored paint comes from `<c:trendline><c:spPr>`;
 * when `<c:name>` is absent, the application-generated label combines the
 * localized trendline kind with the source-series name. We use the invariant
 * OOXML kind names here and keep an authored name verbatim. */
export function trendlineLegendSeries(series: readonly ChartSeries[]): ChartSeries[] {
  const kindLabel = (kind: string): string => {
    switch (kind) {
      case 'exp': return 'Exponential';
      case 'log': return 'Logarithmic';
      case 'poly': return 'Polynomial';
      case 'power': return 'Power';
      case 'movingAvg': return 'Moving Average';
      default: return 'Linear';
    }
  };
  const entries: ChartSeries[] = [];
  for (const source of series) {
    for (const trendline of source.trendLines ?? []) {
      if (trendline.lineHidden === true
        || (trendline.linePaintAuthored === true && trendline.lineColor == null)) continue;
      const fallbackColor = source.lineColor ?? source.color;
      entries.push({
        name: trendline.name
          ?? `${kindLabel(trendline.trendlineType)} (${source.name || 'Series'})`,
        color: trendline.lineColor ?? fallbackColor,
        lineColor: trendline.lineColor ?? fallbackColor,
        lineWidthEmu: trendline.lineWidthEmu,
        lineHidden: false,
        chartexStyle: { lineDash: trendline.lineDash },
        values: [],
        seriesType: 'line',
        showMarker: false,
      });
    }
  }
  return entries;
}


export function legendSeriesWithTrendlines(chart: ChartModel): ChartSeries[] {
  if (legendIsCategoryDriven(
    chart.chartType,
    chart.series.length,
    chart.varyColors !== false,
  ) || chartVariesColorsByPoint(chart)) {
    return chart.series;
  }
  return chart.series.flatMap(series => [series, ...trendlineLegendSeries([series])]);
}
