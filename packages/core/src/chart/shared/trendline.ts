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


function compactTrendlineNumber(value: number, formatCode: string | null | undefined, regionalFormat?: string): ChartLabelSource {
  if (formatCode && formatCode.trim().toLowerCase() !== 'general') {
    return formatChartValLabel(value, formatCode, undefined, undefined, regionalFormat);
  }
  return formatChartVal(Number(value.toPrecision(6)), regionalFormat);
}


function generatedTrendlineLabel(
  tl: ChartTrendline,
  stats: ReturnType<typeof linearTrendlineStats>,
  sourceFormatCode?: string | null,
  regionalFormat?: string,
): ChartLabelText[] {
  if (tl.labelText) return tl.labelText.split(/\r?\n/).map(line => joinLabelText([line]));
  if (!stats) return [];
  const formatCode = tl.labelFormatSourceLinked === true
    ? sourceFormatCode
    : tl.labelFormatCode;
  // The formatted numbers keep the positions of their generated group
  // separators, so the bounded wrapper does not break inside one.
  const lines: ChartLabelText[] = [];
  if (tl.dispEq) {
    const sign = stats.intercept < 0 ? '−' : '+';
    lines.push(joinLabelText([
      'y = ', compactTrendlineNumber(stats.slope, formatCode, regionalFormat), `x ${sign} `,
      compactTrendlineNumber(Math.abs(stats.intercept), formatCode, regionalFormat),
    ]));
  }
  if (tl.dispRSqr) lines.push(joinLabelText(['R² = ', compactTrendlineNumber(stats.rSquared, formatCode, regionalFormat)]));
  return lines;
}


/** From the end of the line to the end of its text: 9 pt in every PowerPoint
 * control, all with 7 pt text (chart-2332-trend2 and -trend3). */
const CURVE_LABEL_GAP_PT = 9;

/** A coefficient in Office's General format of a trendline label: up to five
 * digits, a leading 0 included, and one digit with an exponent outside 0.0001 to
 * 999999 (PowerPoint control chart-2332-trend3 has 0.1107, 592593, 3E+06 and
 * 6E-07; the exact limits are inferred). */
function curveNumber(value: number, formatCode: string | null | undefined, regionalFormat?: string): string {
  if (Number.isNaN(value)) return '#N/A';
  if (formatCode && formatCode.trim().toLowerCase() !== 'general') {
    return joinLabelText([compactTrendlineNumber(value, formatCode, regionalFormat)]).text;
  }
  const size = Math.abs(value);
  if (size > 0 && (size < 1e-4 || size >= 999_999.5)) {
    const [digit, exponent] = value.toExponential(0).split('e');
    return `${digit}E${exponent[0]}${exponent.slice(1).padStart(2, '0')}`;
  }
  const whole = Math.trunc(size).toString().length;
  return formatChartVal(Number(value.toFixed(Math.max(0, 5 - whole))), regionalFormat);
}

/** Text runs of a nonlinear equation and its R², worded like PowerPoint's
 * (control chart-2332-trend3): exponents are raised at two thirds of the size, a
 * factor of one and an added zero are left out (shown there by lines only). */
function curveLabelRuns(
  tl: ChartTrendline, { coefficients, rSquared }: TrendlineCurve, fontSizeHpt: number,
  formatCode: string | null | undefined, regionalFormat?: string,
): ChartTextRun[] {
  const number = (value: number): string => curveNumber(value, formatCode, regionalFormat);
  const runs: ChartTextRun[] = [];
  // Top-aligned, the smaller text stands as high as Office's.
  const raise = (text: string): void => { runs.push({ text, fontSizeHpt: fontSizeHpt * 2 / 3 }); };
  const isOne = (value: number): boolean => Math.abs(value - 1) < 1e-12;
  const factor = (value: number, name: string): string =>
    `${value < 0 ? '-' : ''}${isOne(Math.abs(value)) ? '' : number(Math.abs(value))}${name}`;
  if (tl.dispEq) {
    runs.push({ text: 'y = ' });
    const [constant, rate] = coefficients;
    if (tl.trendlineType === 'exp') {
      runs.push({ text: factor(constant, 'e') });
      raise(factor(rate, 'x'));
    } else if (tl.trendlineType === 'power') {
      runs.push({ text: factor(constant, 'x') });
      raise(number(rate));
    } else {
      const log = tl.trendlineType === 'log';
      const largest = Math.max(...coefficients.map(Math.abs));
      let started = false;
      for (let power = coefficients.length - 1; power >= 0; power--) {
        const value = coefficients[power];
        if (Math.abs(value) <= largest * 1e-12 && !(power === 0 && !started)) continue;
        const term = started ? Math.abs(value) : value;
        const joint = started ? (value < 0 ? ' - ' : ' + ') : '';
        runs.push({ text: joint + (power === 0 ? number(term) : factor(term, log ? 'ln(x)' : 'x')) });
        if (power > 1) raise(String(power));
        started = true;
      }
    }
  }
  if (tl.dispRSqr) runs.push({ text: `${tl.dispEq ? '\n' : ''}R² = ${number(rSquared)}` });
  return runs;
}


function drawTrendlineLabel(
  ctx: CanvasRenderingContext2D,
  tl: ChartTrendline,
  stats: ReturnType<typeof linearTrendlineStats>,
  ptToPx: number,
  labelContext?: TrendlineLabelContext,
  sourceFormatCode?: string | null,
  curve?: TrendlineCurve | null,
): void {
  if (!labelContext) return;
  const labelLines = generatedTrendlineLabel(tl, stats, sourceFormatCode, labelContext.chart.regionalFormat);
  // Authored text wins over a generated equation.
  const generatesCurve = curve != null && !tl.labelText && !tl.labelRichRuns?.length
    && (tl.dispEq === true || tl.dispRSqr === true);
  if (labelLines.length === 0 && !generatesCurve) return;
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
  const runs = generatesCurve ? curveLabelRuns(
    tl, curve, fontPx / ptToPx * 100,
    tl.labelFormatSourceLinked === true ? sourceFormatCode : tl.labelFormatCode, chart.regionalFormat,
  ) : tl.labelRichRuns;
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
    generatesCurve ? CURVE_LABEL_GAP_PT * ptToPx - insets.right : undefined,
  );
  if (!placement) return;

  ctx.save();
  if (placement.automatic && !generatesCurve) {
    ctx.beginPath();
    ctx.rect(plotRect.x, plotRect.y, plotRect.w, plotRect.h);
    ctx.clip();
  }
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
  const alignment = tl.labelTextAlign ?? (generatesCurve ? 'ctr' : undefined);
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
  } : { range: [1, count], toX: x => toX(x - 1) };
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
  for (let i = 0; i < s.values.length; i++) {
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
    const candidateStats = tl.trendlineType === 'linear'
      ? linearTrendlineStats(equationXs, ys, tl.intercept)
      : null;
    const stats = candidateStats && [
      candidateStats.slope,
      candidateStats.intercept,
      candidateStats.rSquared,
    ].every(Number.isFinite)
      ? candidateStats
      : null;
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
    drawTrendlineLabel(ctx, tl, stats, ptToPx, labelContext ? {
      ...labelContext,
      automaticAnchor: mapped.at(-1),
    } : undefined, s.valFormatCode, tl.trendlineType === 'linear' || tl.trendlineType === 'movingAvg'
      || (!tl.dispEq && !tl.dispRSqr) ? null
      : fitTrendlineCurve(equationXs, ys, tl.trendlineType, tl.order, tl.intercept));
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
