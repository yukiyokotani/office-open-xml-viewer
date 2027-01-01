import { writeFileSync } from 'node:fs';
import { afterEach, describe, expect, it, vi } from 'vitest';
import type { ChartModel, ChartRect, ChartSeries, ChartSeriesDataLabels } from '../types/chart';
import { renderChart } from './renderer.js';
import { renderChartExChart } from './chart-ex-renderer.js';
import { renderSimpleThreeDChart } from './three-d-renderer.js';
import { renderRegionMapChart } from './region-map-renderer.js';
import { chartPaintTexts } from '../fonts/chart-paint-texts.js';
import { planParetoLayout } from './pareto-layout.js';
import originMain from './category-separators.origin-main.json';

// Scope guard for #2346 on chart category text (chart-number-format.ts
// `localizedCategoryText`): separators only. For one representative chart per
// paint-site class,
// - en-US matches the frozen origin/main capture, with day-spaced date
//   ticks for the four half-day major interval cases (#2369), whose labels
//   sit at the centre of their day as in PowerPoint (#2332);
// - fr-FR paints the same labels in the same places, differing only in the
//   decimal (`,`) and group (U+202F) separators of numbers;
// - authored text (no numbers, no formats) paints under fr-FR exactly what
//   origin/main painted under fr-FR, wrapping included;
// - a text category that merely looks like a number is not repainted;
// - font demand (`chartPaintTexts`) covers every character painted.


interface Label { text: string; x: number; y: number; align: string; baseline: string; font: string }
interface Segment { x1: number; y1: number; x2: number; y2: number }

interface FilledRect { x: number; y: number; w: number; h: number }
interface ArcCall { r: number }

function recordingContext(): {
  ctx: CanvasRenderingContext2D; labels: Label[]; segments: Segment[]; rects: FilledRect[]; arcs: ArcCall[];
} {
  const rects: FilledRect[] = [];
  const arcs: ArcCall[] = [];
  const labels: Label[] = [];
  const segments: Segment[] = [];
  const path: Array<{ x: number; y: number }> = [];
  const state: Record<string, unknown> = {
    font: '10px sans-serif', fillStyle: '#000', strokeStyle: '#000', lineWidth: 1,
    textAlign: 'start', textBaseline: 'alphabetic', globalAlpha: 1, lineCap: 'butt', lineJoin: 'miter',
  };
  const handler: ProxyHandler<Record<string, unknown>> = {
    get(_target, prop: string) {
      if (prop in state && typeof state[prop] !== 'function') return state[prop];
      switch (prop) {
        case 'measureText': return (text: string) => ({ width: Array.from(String(text)).length * 7 });
        case 'beginPath': return () => { path.length = 0; };
        case 'moveTo': return (x: number, y: number) => { path.length = 0; path.push({ x, y }); };
        case 'lineTo': return (x: number, y: number) => { path.push({ x, y }); };
        case 'stroke': return () => {
          if (path.length === 2) segments.push({ x1: path[0].x, y1: path[0].y, x2: path[1].x, y2: path[1].y });
        };
        case 'fillText': return (text: string, x: number, y: number) => labels.push({
          text, x, y, align: String(state.textAlign), baseline: String(state.textBaseline), font: String(state.font),
        });
        case 'getLineDash': return () => [];
        case 'fillRect': return (x: number, y: number, w: number, h: number) => { rects.push({ x, y, w, h }); };
        case 'rect': return (x: number, y: number, w: number, h: number) => { rects.push({ x, y, w, h }); };
        case 'arc': return (_x: number, _y: number, r: number) => { arcs.push({ r }); };
        case 'ellipse': return (_x: number, _y: number, rx: number, ry: number) => { arcs.push({ r: Math.min(rx, ry) }); };
        case 'createLinearGradient':
        case 'createRadialGradient': return () => ({ addColorStop() {} });
        case 'createPattern': return () => null;
        default: return () => undefined;
      }
    },
    set(_target, prop: string, value) { state[prop] = value; return true; },
  };
  return { ctx: new Proxy(state, handler) as unknown as CanvasRenderingContext2D, labels, segments, rects, arcs };
}

function series(over: Partial<ChartSeries> = {}): ChartSeries {
  return { name: 'S1', color: '4472C4', values: [10, 20], ...over };
}

function model(over: Partial<ChartModel>): ChartModel {
  return {
    chartType: 'clusteredColumn',
    title: null,
    categories: ['Alpha', 'Beta'],
    series: [series()],
    showDataLabels: false,
    valMin: 0,
    valMax: 20,
    catAxisTitle: null,
    valAxisTitle: null,
    catAxisHidden: false,
    valAxisHidden: false,
    catAxisLineHidden: false,
    valAxisLineHidden: true,
    plotAreaBg: null,
    chartBg: null,
    showLegend: false,
    legendPos: null,
    catAxisCrossBetween: 'between',
    valAxisMajorTickMark: 'none',
    catAxisMajorTickMark: 'none',
    titleFontSizeHpt: null,
    titleFontColor: null,
    titleFontFace: null,
    catAxisFontSizeHpt: 1000,
    valAxisFontSizeHpt: 1000,
    dataLabelFontSizeHpt: null,
    subtotalIndices: [],
    valAxisMajorGridlines: false,
    ...over,
  };
}

const RECT: ChartRect = { x: 0, y: 0, w: 640, h: 360 };

function render(chart: ChartModel, rect: ChartRect = RECT): ReturnType<typeof recordingContext> {
  const rec = recordingContext();
  renderChart(
    rec.ctx, chart, rect, 1, 0,
    { render: renderSimpleThreeDChart }, { render: renderRegionMapChart }, undefined,
    { render: renderChartExChart },
  );
  return rec;
}

afterEach(() => { vi.unstubAllGlobals(); });


function inLocale<T>(locale: string, run: () => T): T {
  vi.stubGlobal('navigator', { language: locale });
  try { return run(); } finally { vi.unstubAllGlobals(); }
}

/** fr-FR text with its separators mapped back to the invariant pair. */
const invariant = (text: string): string => text.replace(/,/g, '.').replace(/\u202f/g, ',');

/** The model with every `categoriesNumeric` removed: the pre-#2346 input. */
function withoutProvenance(chart: ChartModel): ChartModel {
  const { categoriesNumeric: _chart, ...rest } = chart;
  return {
    ...rest,
    series: chart.series.map(({ categoriesNumeric: _series, ...series }) => series),
  };
}

const labelled: ChartSeriesDataLabels = { showVal: false, showCatName: true, showSerName: false, showPercent: false };
const secondaryAxis = { min: 0, max: 20, title: null, hidden: false, lineHidden: true, majorTickMark: 'none', fontSizeHpt: 1000 };
const table = { showHorzBorder: true, showVertBorder: true, showOutline: true, showKeys: false } as never;

interface Site {
  name: string;
  chart: ChartModel;
  /** Labels en-US paints that come from a category (a subset of all labels). */
  en: string[];
  /** The same labels under fr-FR. */
  fr: string[];
  /** The labels go through a number format, so provenance plays no part. */
  formatted?: boolean;
  /** Authored text only: fr-FR must paint exactly what origin/main painted
   * under fr-FR (frozen as `frSites`). */
  authored?: boolean;
  /** `false`: fr-FR keeps some raw `.` on purpose, so it is checked against
   * `fr` alone and not by mapping its separators back. */
  frInvariant?: boolean;
  /** A region map demands every font subset (its labels come from geodata). */
  fontDemandAll?: boolean;
}

const AUTHORED_DIGITS = ['1 234 567 890', '123 456', '2 345 678 901', '234 567', 'C', 'D', 'E', 'F'];
const TRENDLINE_EN = ['y = 1,234,567.5x - 234,567.5'];
const TRENDLINE_FR = ['y = 1\u202f234\u202f567,5x - 234\u202f567,5'];
const WRAPPED = ['North America', 'Region', 'South Asia', 'Pacific', 'East', 'West', 'Mid', 'Up'];

const sites: Site[] = [
  {
    name: 'column axis',
    chart: model({ categories: ['1.2', '1234.5'], categoriesNumeric: true }),
    en: ['1.2', '1234.5'],
    fr: ['1,2', '1234,5'],
  },
  {
    name: 'column axis under a grouping code',
    formatted: true,
    chart: model({ categories: ['1.2', '1234.5'], categoriesNumeric: true, catAxisFormatCode: '#,##0.00' }),
    en: ['1.20', '1,234.50'],
    fr: ['1,20', '1\u202f234,50'],
  },
  {
    name: 'line point label (showCatName) and its axis',
    chart: model({
      chartType: 'line', categories: ['1.2', '2.5'], categoriesNumeric: true,
      series: [series({ seriesDataLabels: labelled })],
    }),
    en: ['1.2', '2.5', '1.2', '2.5'],
    fr: ['1,2', '2,5', '1,2', '2,5'],
  },
  {
    // The first series' cache code (0%) is not a legend format: the legend
    // paints the raw category.
    name: 'pie legend and slice labels',
    chart: model({
      chartType: 'pie', categories: ['0.25', '0.75'], categoriesNumeric: true, showLegend: true, legendPos: 'r',
      series: [series({ seriesDataLabels: labelled, catFormatCode: '0%' })],
    }),
    en: ['0.25', '0.75', '0.25', '0.75'],
    fr: ['0,25', '0,75', '0,25', '0,75'],
  },
  {
    // A scatter X label is the X value formatted as a number (General here),
    // whatever the source kind: the formatter paints the separator.
    name: 'scatter X label, per-series X lists',
    formatted: true,
    chart: model({
      chartType: 'scatter', categories: ['1.25', '2.75'], categoriesNumeric: true, valMax: 40,
      series: [
        series({ seriesType: 'scatter', seriesDataLabels: labelled }),
        series({ seriesType: 'scatter', name: 'S2', values: [30, 40], categories: ['3.25', '4.75'], categoriesNumeric: true, seriesDataLabels: labelled }),
      ],
    }),
    en: ['1.25', '2.75', '3.25', '4.75'],
    fr: ['1,25', '2,75', '3,25', '4,75'],
  },
  {
    name: 'data table header',
    chart: model({ dataTable: table, categories: ['1.2', '2.5'], categoriesNumeric: true }),
    en: ['1.2', '2.5'],
    fr: ['1,2', '2,5'],
  },
  {
    name: 'secondary category axis from the secondary series\' own list',
    chart: model({
      categories: ['Alpha'],
      secondaryValAxis: secondaryAxis, secondaryCatAxis: { ...secondaryAxis, crosses: 'max' },
      series: [series({ values: [1] }), series({ values: [2], useSecondaryAxis: true, categories: ['1.2'], categoriesNumeric: true })],
    }),
    en: ['1.2'],
    fr: ['1,2'],
  },
  {
    name: '3-D column axis',
    chart: model({
      chartType: 'clusteredBar',
      threeD: { rotationX: 15, rotationY: 20, perspective: 30 },
      plotGroups: [{ kind: 'bar3D', seriesStart: 0, seriesCount: 1, categoryAxis: 'primary', valueAxis: 'primary', seriesAxis: 'none', varyColors: false, barDirection: 'col', grouping: 'clustered' }],
      categories: ['1.2', '2.5'], categoriesNumeric: true,
    }),
    en: ['1.2', '2.5'],
    fr: ['1,2', '2,5'],
  },
  {
    // Authored no-break spaces are ordinary break opportunities and rejoin
    // as U+0020, in every locale.
    name: 'column axis wrapping authored no-break spaces',
    chart: model({
      categories: ['North\u00a0America\u00a0Region', 'South\u202fAsia\u2007Pacific', 'East', 'West', 'Mid', 'Up'],
      series: [series({ values: [1, 2, 3, 4, 5, 6] })],
    }),
    authored: true,
    en: WRAPPED,
    fr: WRAPPED,
  },
  {
    // A caller-supplied string is painted as supplied, whatever it carries,
    // with or without an axis format code.
    name: 'column axis with a caller-supplied U+0000',
    authored: true,
    chart: model({ categories: ['A\u0000B', 'C\u0000D'], catAxisFormatCode: '#,##0' }),
    en: ['A\u0000B', 'C\u0000D'],
    fr: ['A\u0000B', 'C\u0000D'],
  },
  {
    // ChartEx histogram: bin labels are generated around formatted edges and
    // reach the column renderer as plain categories; the edges' generated
    // group separators are still held when the label wraps.
    name: 'ChartEx histogram bin labels',
    formatted: true,
    frInvariant: false,
    chart: model({
      chartType: 'histogram', categories: [], valMax: undefined,
      chartexHistogramBinning: { binCount: 8 },
      series: [series({ values: [1234.5, 2345.5, 3456.5, 4567.5, 5678.5], valFormatCode: '#,##0.0' })],
    }),
    en: ['[1,234.5,', '1,790.0)'],
    fr: ['[1\u202f234,5,', '1\u202f790,0)'],
  },
  {
    // fr-FR groups with U+202F, but authored text is not a grouped number:
    // a space between digits wraps as in every other locale.
    name: 'column axis wrapping authored digit-space-digit text',
    authored: true,
    chart: model({
      categories: ['1\u202f234\u202f567\u202f890\u202f123\u202f456', '2\u00a0345\u00a0678\u00a0901\u00a0234\u00a0567', 'C', 'D', 'E', 'F'],
      series: [series({ values: [1, 2, 3, 4, 5, 6] })],
    }),
    en: AUTHORED_DIGITS,
    fr: AUTHORED_DIGITS,
  },
  {
    // The group separators a number format generates stay with their
    // digits; the format's own literal space is a break opportunity.
    name: 'column axis wrapping a grouped number',
    formatted: true,
    chart: model({
      categories: ['1234567', '2345678', '3', '4', '5', '6'], categoriesNumeric: true,
      catAxisFormatCode: '#,##0" units sold today"',
      series: [series({ values: [1, 2, 3, 4, 5, 6] })],
    }),
    en: ['1,234,567', '2,345,678'],
    fr: ['1\u202f234\u202f567', '2\u202f345\u202f678'],
  },
  {
    // A series that shares the chart's labels but opted out of their numeric
    // provenance (a hierarchy source over the same formula) paints them raw.
    name: 'column point labels of a series opted out of the shared provenance',
    chart: model({
      categories: ['1.2', '2.5'], categoriesNumeric: true, catAxisHidden: true,
      series: [
        series({ seriesDataLabels: labelled }),
        series({ name: 'S2', seriesDataLabels: labelled, categoriesNumeric: false }),
      ],
    }),
    en: ['1.2', '1.2', '2.5', '2.5'],
    fr: ['1,2', '1.2', '2,5', '2.5'],
    frInvariant: false,
  },
  {
    name: 'ChartEx waterfall axis',
    chart: model({ chartType: 'waterfall', categories: ['1.2', '2.5'], categoriesNumeric: true }),
    en: ['1.2', '2.5'],
    fr: ['1,2', '2,5'],
  },
  {
    name: 'ChartEx funnel labels',
    chart: model({ chartType: 'funnel', categories: ['1.2', '2.5'], categoriesNumeric: true }),
    en: ['1.2', '2.5'],
    fr: ['1,2', '2,5'],
  },
  {
    name: 'ChartEx box-and-whisker axis',
    chart: model({
      chartType: 'boxWhisker', categories: ['1.25'], categoriesNumeric: true,
      series: [series({ values: [] })],
      chartexBox: {
        categories: ['1.25'],
        series: [{
          name: 'S1', color: '4472C4', valuesByCategory: [[1, 2, 3, 4, 5]],
          meanMarker: false, meanLine: false, showOutliers: false, showNonoutliers: false,
          quartileMethod: 'inclusive',
        }],
      },
    }),
    en: ['1.25'],
    fr: ['1,25'],
  },
  {
    // One level of numeric cells: each row is its single label.
    name: 'ChartEx treemap single-level labels',
    chart: model({
      chartType: 'treemap', categories: ['1.25', '2.75'], categoriesNumeric: true, showLegend: true, legendPos: 'r',
      series: [series({ values: [3, 5] })],
      chartexTreemap: { rows: [{ path: ['1.25'], size: 3 }, { path: ['2.75'], size: 5 }] },
    }),
    en: ['1.25', '2.75'],
    fr: ['1,25', '2,75'],
  },
  {
    name: 'ChartEx sunburst single-level labels',
    chart: model({
      chartType: 'sunburst', categories: ['1.25', '2.75'], categoriesNumeric: true, showLegend: true, legendPos: 'r',
      series: [series({ values: [3, 5] })],
      chartexSunburst: { rows: [{ path: ['1.25'], size: 3 }, { path: ['2.75'], size: 5 }] },
    }),
    en: ['1.25', '2.75'],
    fr: ['1,25', '2,75'],
  },
  {
    // A hierarchy is authored text at every level, whatever the list flag
    // of a hand-built model says.
    name: 'ChartEx treemap multi-level labels',
    authored: true,
    chart: model({
      chartType: 'treemap', categories: ['1.25', '2.75'], categoriesNumeric: true, showLegend: true, legendPos: 'r',
      series: [series({ values: [3, 5] })],
      chartexTreemap: { rows: [{ path: ['0.5', '1.25'], size: 3 }, { path: ['0.5', '2.75'], size: 5 }] },
    }),
    en: ['0.5', '0.5'],
    fr: ['0.5', '0.5'],
    frInvariant: false,
  },
  {
    // A flag belongs to the list the text came from. A line chart's point
    // labels read the shared list, so a series' own numeric list does not
    // make the shared text numeric. (Area and stock labels take the same
    // path: `sharedCategoriesNumeric` into the shared data-label painters.)
    name: 'line point labels read the shared text list beside an own numeric list',
    authored: true,
    frInvariant: false,
    chart: model({
      chartType: 'line', categories: ['1.2', '2.5'], catAxisHidden: true,
      series: [series({ seriesDataLabels: labelled, categories: ['7.5', '8.5'], categoriesNumeric: true })],
    }),
    en: ['1.2', '2.5'],
    fr: ['1.2', '2.5'],
  },
  {
    // A shorter own numeric list: its own entry is numeric, the entry it
    // falls back to in the shared text list is not.
    name: 'column point labels falling back from a shorter own numeric list',
    frInvariant: false,
    chart: model({
      categories: ['7.5', '2.5'], catAxisHidden: true,
      series: [
        series({ values: [5, 6] }),
        series({ name: 'S2', values: [12, 8], seriesDataLabels: labelled, categories: ['1.5'], categoriesNumeric: true }),
      ],
    }),
    en: ['1.5', '2.5'],
    fr: ['1,5', '2.5'],
  },
  {
    name: '3-D column point labels falling back from a shorter own numeric list',
    frInvariant: false,
    chart: model({
      chartType: 'clusteredBar', catAxisHidden: true,
      threeD: { rotationX: 15, rotationY: 20, perspective: 30 },
      plotGroups: [{ kind: 'bar3D', seriesStart: 0, seriesCount: 1, categoryAxis: 'primary', valueAxis: 'primary', seriesAxis: 'none', varyColors: false, barDirection: 'col', grouping: 'clustered' }],
      categories: ['7.5', '2.5'],
      series: [series({ seriesDataLabels: labelled, categories: ['1.5'], categoriesNumeric: true })],
    }),
    en: ['1.5', '2.5'],
    fr: ['1,5', '2.5'],
  },
  {
    name: 'line date axis with half-day major interval',
    formatted: true,
    chart: model({
      chartType: 'line', categories: ['45658', '45659'], catAxisIsDate: true,
      catAxisBaseTimeUnit: 'days', catAxisMajorTimeUnit: 'days', catAxisMajorUnit: 0.5,
    }),
    en: ['45658', '45659'],
    fr: ['45658', '45659'],
  },
  {
    name: 'column date axis with half-day major interval',
    formatted: true,
    chart: model({
      chartType: 'clusteredColumn', categories: ['45658', '45659'], catAxisIsDate: true,
      catAxisBaseTimeUnit: 'days', catAxisMajorTimeUnit: 'days', catAxisMajorUnit: 0.5,
    }),
    en: ['45658', '45659'],
    fr: ['45658', '45659'],
  },
  {
    name: 'area date axis with half-day major interval',
    formatted: true,
    chart: model({
      chartType: 'area', categories: ['45658', '45659'], catAxisIsDate: true,
      catAxisBaseTimeUnit: 'days', catAxisMajorTimeUnit: 'days', catAxisMajorUnit: 0.5,
    }),
    en: ['45658', '45659'],
    fr: ['45658', '45659'],
  },
  {
    name: 'stock date axis with half-day major interval',
    formatted: true,
    chart: model({
      chartType: 'stock', categories: ['45658', '45659'], catAxisIsDate: true,
      catAxisBaseTimeUnit: 'days', catAxisMajorTimeUnit: 'days', catAxisMajorUnit: 0.5,
      series: [
        series({ name: 'High', values: [18, 19] }),
        series({ name: 'Low', values: [5, 6] }),
        series({ name: 'Close', values: [10, 12] }),
      ],
    }),
    en: ['45658', '45659'],
    fr: ['45658', '45659'],
  },
  {
    // plotVisOnly leaves no shared list (its only label is hidden) and
    // removes the first series, so the renderer falls back to the surviving
    // series' own text list. A series that stated the provenance of the
    // former shared list must not apply it to that text.
    name: 'line point labels after visibility filtering replaced the shared list',
    authored: true,
    frInvariant: false,
    chart: model({
      chartType: 'line', plotVisibleOnly: true,
      categories: ['1.5'], categoriesNumeric: true, categorySourceHidden: [true, false],
      series: [
        series({ values: [1, 2], sourceHidden: [true, true] }),
        series({ name: 'S2', values: [3, 4], categories: ['x', '2.3'], seriesDataLabels: labelled }),
        series({ name: 'S3', values: [5, 6], categoriesNumeric: true, seriesDataLabels: labelled }),
      ],
    }),
    en: ['2.3', '2.3', '2.3'],
    fr: ['2.3', '2.3', '2.3'],
  },
  {
    // The label is looked up by its stored text and entity id; what is
    // painted follows the label list's provenance.
    name: 'ChartEx region map label',
    fontDemandAll: true,
    chart: model({
      chartType: 'regionMap', categories: ['1.25'], categoriesNumeric: true,
      series: [series({ values: [850] })],
      chartexRegionMap: {
        rows: [{ label: '1.25', entityId: 'USA', value: 850 }],
        regionLabelLayout: 'showAll',
        geography: { projectionType: 'robinson', cachePresent: false },
      },
    }),
    en: ['1.25'],
    fr: ['1,25'],
  },
  {
    // Data labels: the value's generated group separators are not word
    // boundaries for the bounded wrapper.
    name: 'column value labels under a grouping code',
    formatted: true,
    chart: model({
      categories: ['A', 'B'], valMax: 3000000, catAxisHidden: true, valAxisHidden: true,
      series: [series({
        name: 'Net sales volume', values: [1234567, 2345678],
        seriesDataLabels: { showVal: true, showCatName: false, showSerName: true, showPercent: false, formatCode: '#,##0', separator: ' ' },
      })],
    }),
    en: ['Net sales volume 1,234,567', 'Net sales volume 2,345,678'],
    fr: ['Net sales volume 1\u202f234\u202f567', 'Net sales volume 2\u202f345\u202f678'],
  },
  {
    name: 'pie value labels under a grouping code',
    formatted: true,
    chart: model({
      chartType: 'pie', categories: ['A', 'B'],
      series: [series({
        name: 'Net sales volume', values: [1234567, 2345678],
        seriesDataLabels: { showVal: true, showCatName: false, showSerName: true, showPercent: false, formatCode: '#,##0', separator: ' ' },
      })],
    }),
    en: ['Net sales volume', '1,234,567', 'Net sales volume', '2,345,678'],
    fr: ['Net sales volume', '1\u202f234\u202f567', 'Net sales volume', '2\u202f345\u202f678'],
  },
  {
    name: '3-D column value labels under a grouping code',
    formatted: true,
    chart: model({
      chartType: 'clusteredBar', valMax: 3000000,
      threeD: { rotationX: 15, rotationY: 20, perspective: 30 },
      plotGroups: [{ kind: 'bar3D', seriesStart: 0, seriesCount: 1, categoryAxis: 'primary', valueAxis: 'primary', seriesAxis: 'none', varyColors: false, barDirection: 'col', grouping: 'clustered' }],
      categories: ['A', 'B'],
      series: [series({
        name: 'Net sales volume', values: [1234567, 2345678],
        seriesDataLabels: { showVal: true, showCatName: false, showSerName: true, showPercent: false, formatCode: '#,##0', separator: ' ' },
      })],
    }),
    en: ['Net sales volume 1,234,567', 'Net sales volume 2,345,678'],
    fr: ['Net sales volume 1\u202f234\u202f567', 'Net sales volume 2\u202f345\u202f678'],
  },
  {
    name: 'trendline equation under a grouping code',
    formatted: true,
    chart: model({
      chartType: 'line', categories: ['A', 'B', 'C'], valMax: 4000000,
      series: [series({
        values: [1000000, 2234567.5, 3469135],
        trendLines: [{ trendlineType: 'linear', dispEq: true, dispRSqr: true, labelFormatCode: '#,##0.0' }],
      })],
    }),
    en: TRENDLINE_EN,
    fr: TRENDLINE_FR,
  },
  {
    // The first series' source is a hierarchy (the shared flag is absent); a
    // later numeric series over the same cells opts in.
    name: 'column point labels of a series opted in to numeric provenance',
    chart: model({
      categories: ['1.2', '2.5'], catAxisHidden: true,
      series: [
        series({ seriesDataLabels: labelled }),
        series({ name: 'S2', seriesDataLabels: labelled, categoriesNumeric: true }),
      ],
    }),
    en: ['1.2', '1.2', '2.5', '2.5'],
    fr: ['1.2', '1,2', '2.5', '2,5'],
    frInvariant: false,
  },
  {
    name: 'ChartEx waterfall axis wrapping a grouped number',
    formatted: true,
    chart: model({
      chartType: 'waterfall', categories: ['1234567', '2345678', '3', '4', '5', '6'], categoriesNumeric: true,
      catAxisFormatCode: '#,##0" units sold today"',
      series: [series({ values: [1, 2, 3, 4, 5, 6] })],
    }),
    en: ['1,234,567', '2,345,678'],
    fr: ['1\u202f234\u202f567', '2\u202f345\u202f678'],
  },
  {
    name: 'data table header wrapping a grouped number',
    formatted: true,
    chart: model({
      dataTable: table, categories: ['1234567', '2345678', '3', '4', '5', '6'], categoriesNumeric: true,
      catAxisFormatCode: '#,##0" units sold today"',
      series: [series({ values: [1, 2, 3, 4, 5, 6] })],
    }),
    en: ['1,234,567', '2,345,678'],
    fr: ['1\u202f234\u202f567', '2\u202f345\u202f678'],
  },
  {
    // Sorted Pareto bars: the reordered labels keep the provenance of the
    // list they came from.
    name: 'ChartEx Pareto axis',
    chart: model({
      chartType: 'pareto', categories: ['1.25', '2.75'], categoriesNumeric: true, valMax: undefined,
      series: [series({ values: [3, 5] })],
    }),
    en: ['2.75', '1.25'],
    fr: ['2,75', '1,25'],
  },
];

/** `tests/fixtures`-style frozen output under en-US. The file's
 * `capturedFrom` records the source and the date tick correction.
 * To capture again, copy this test file into a checkout of
 * the revision to freeze and run it with `CHART_CATEGORY_FIXTURE_OUT=<path>`
 * (that revision ignores `categoriesNumeric`). */
const records = (labels: Label[]) => labels.map(entry => [entry.text, entry.x, entry.y, entry.align, entry.baseline, entry.font]);

describe('chart category text: separators only (#2346)', () => {
  const captureTo = process.env.CHART_CATEGORY_FIXTURE_OUT;
  if (captureTo) {
    it('captures the en-US fixture', () => {
      writeFileSync(captureTo, `${JSON.stringify({
        capturedFrom: process.env.CHART_CATEGORY_FIXTURE_REVISION,
        sites: Object.fromEntries(sites.map(site => [site.name, records(inLocale('en-US', () => render(site.chart)).labels)])),
        frSites: Object.fromEntries(sites.filter(site => site.authored)
          .map(site => [site.name, records(inLocale('fr-FR', () => render(site.chart)).labels)])),
      })}\n`);
    });
    return;
  }

  for (const site of sites) {
    it(site.name, () => {
      const en = inLocale('en-US', () => render(site.chart)).labels;
      const fr = inLocale('fr-FR', () => render(site.chart)).labels;
      // en-US: compare every label, position and font with the fixture.
      expect(records(en)).toEqual((originMain.sites as Record<string, unknown>)[site.name]);
      const categoryLabels = new Set(site.en);
      expect(en.map(entry => entry.text).filter(text => categoryLabels.has(text))).toEqual(site.en);
      // fr-FR: the same labels in the same places; only separators differ.
      expect(fr.map(({ text: _text, ...placed }) => placed)).toEqual(en.map(({ text: _text, ...placed }) => placed));
      if (site.frInvariant !== false) {
        expect(fr.map(entry => ({ ...entry, text: invariant(entry.text) }))).toEqual(en);
      }
      // Authored text: fr-FR is origin/main's fr-FR output, unchanged.
      if (site.authored) {
        expect(records(fr)).toEqual((originMain.frSites as Record<string, unknown>)[site.name]);
      }
      const localized = new Set(site.fr);
      expect(fr.map(entry => entry.text).filter(text => localized.has(text))).toEqual(site.fr);
    });
  }

  it('font demand covers every character the sites paint under fr-FR', () => {
    for (const site of sites) {
      const demanded = inLocale('fr-FR', () => chartPaintTexts(site.chart));
      if (site.fontDemandAll) {
        expect(demanded, site.name).toBe('all');
        continue;
      }
      expect(demanded, site.name).not.toBe('all');
      const covered = new Set(Array.from((demanded as readonly string[]).join('')));
      const painted = inLocale('fr-FR', () => render(site.chart)).labels.flatMap(entry => Array.from(entry.text));
      expect(painted.filter(char => !covered.has(char)), site.name).toEqual([]);
    }
  });

  it('a text category that reads like a number is not repainted', () => {
    for (const site of sites) {
      if (site.formatted) continue;
      const text = withoutProvenance(site.chart);
      const fr = inLocale('fr-FR', () => render(text)).labels.map(entry => entry.text);
      const categoryLabels = new Set(site.en);
      expect(fr.filter(label => categoryLabels.has(label)), site.name).toEqual(site.en);
    }
  });
});

it.skipIf(Boolean(process.env.CHART_CATEGORY_FIXTURE_OUT))('paints projected style separators on chart axes and includes them in font demand', () => {
  const chart = {
    ...model({
      categories: ['001.20', '1234.5'], categoriesNumeric: true,
      valAxisFormatCode: '#,##0.0', valMin: 1000, valMax: 2000, valAxisMajorUnit: 500,
      series: [series({ values: [1250, 1750] })],
    }),
    __catAxisFormatLocales: ['de'],
    __valAxisFormatLocales: ['fr'],
  };
  const labels = render(chart).labels.map(label => label.text);
  expect(labels).toContain('001,20');
  expect(labels).toContain('1\u202f500,0');
  expect(chartPaintTexts(chart)).toContain(',\u202f');
});

// The column renderer lets a numeric label overhang its slot by a small
// metric tolerance. Locale must not change the decision.
describe.skipIf(Boolean(process.env.CHART_CATEGORY_FIXTURE_OUT))('numeric category overhang', () => {
  it.each([
    ['#,##0', '1234', ['1,234', '1.234', '1\u202f234', '1\u00a0234'], true],
    ['#,##0.0', '1234.5', ['1,234.5', '1.234,5', '1\u202f234,5', '1\u00a0234,5'], false],
  ] as const)('keeps the en-US overhang decision for %s in every document locale', (code, value, labels, toleratesOverhang) => {
    const chart = model({
      categories: [value], categoriesNumeric: true, catAxisFormatCode: code,
      series: [series({ values: [10] })],
    });
    for (const [index, locale] of ['en-US', 'de-DE', 'fr-FR', 'fr-CA'].entries()) {
      const label = labels[index];
      const lines = (slotWidth: number) => inLocale('en-US', () => render({
        ...chart,
        regionalFormat: locale,
        plotAreaManualLayout: { layoutTarget: 'inner', x: 0.2, y: 0.2, w: slotWidth / 200, h: 0.5 },
      }, { x: 0, y: 0, w: 200, h: 200 }).labels.map(entry => entry.text));
      const width = label.length * 7;
      expect(lines(width), locale).toContain(label);
      expect(lines(width - 1).includes(label), locale).toBe(toleratesOverhang);
      expect(lines(width - 2), locale).not.toContain(label);
    }
  });
});

// A Pareto layout reorders labels taken per point from the series' own list
// or the chart's; each keeps the provenance of the list it came from.
describe.skipIf(Boolean(process.env.CHART_CATEGORY_FIXTURE_OUT))('Pareto reordering keeps per-label provenance', () => {
  const layout = (own: string[], ownNumeric: boolean | undefined) => planParetoLayout(
    series({ values: [3, 5], categories: own, categoriesNumeric: ownNumeric }),
    ['1', '2.5'],
    { sortDescending: true, chartCategoriesNumeric: true },
  );
  // Imported here, not at the top: the frozen-fixture capture runs this file
  // on a revision that predates the module.
  const provenance = async (plan: ReturnType<typeof layout>) => {
    const { categoryNumericAt } = await import('./derived-category-labels.js');
    return plan.categories.map((_, index) => categoryNumericAt(plan.categories, plan.categoriesNumeric, index));
  };

  it('a shared numeric label stays numeric beside an unflagged own label', async () => {
    const plan = layout(['1'], undefined);
    expect(plan.categories).toEqual(['2.5', '1']);
    expect(await provenance(plan)).toEqual([true, undefined]);
    // The reordered series paints from the same list with the same record.
    expect(plan.orderedSeries.categories).toBe(plan.categories);
  });

  it('a uniform list keeps a plain list flag', async () => {
    const numeric = layout(['1'], true);
    expect(numeric.categoriesNumeric).toBe(true);
    expect(await provenance(numeric)).toEqual([true, true]);
    const text = planParetoLayout(series({ values: [3, 5], categories: ['1.5', '2.5'] }), ['1', '2.5'], {
      sortDescending: true, chartCategoriesNumeric: true,
    });
    expect(text.categoriesNumeric).toBeUndefined();
    expect(await provenance(text)).toEqual([undefined, undefined]);
  });

  it('a label that falls back to the chart text list is not numeric because the own list is', async () => {
    // Own numeric list shorter than the series; the chart's list is text.
    const plan = planParetoLayout(
      series({ values: [3, 5], categories: ['1.5'], categoriesNumeric: true }),
      ['7.5', '2.5'],
      { sortDescending: true, chartCategoriesNumeric: undefined },
    );
    expect(plan.categories).toEqual(['2.5', '1.5']);
    expect(await provenance(plan)).toEqual([undefined, true]);
  });

  it('paints the point label and the axis of a mixed list alike', () => {
    const chart = model({
      chartType: 'pareto', categories: ['1', '2.5'], categoriesNumeric: true, valMax: undefined,
      series: [series({ values: [3, 5], categories: ['1'], seriesDataLabels: labelled })],
    });
    const fr = inLocale('fr-FR', () => render(chart)).labels.map(entry => entry.text);
    expect(fr.filter(text => text === '2,5').length).toBeGreaterThanOrEqual(2);
    expect(fr).not.toContain('2.5');
  });
});

// Histogram bin labels reach the column delegate as plain categories with
// the positions of their generated separators recorded beside the list; a
// point label that shows the category composes with those positions.
describe.skipIf(Boolean(process.env.CHART_CATEGORY_FIXTURE_OUT))('histogram point labels hold their edges', () => {
  it('wraps a narrow fr-FR bin label where en-US wraps it', () => {
    const chart = model({
      chartType: 'histogram', categories: [], valMax: undefined, catAxisHidden: true, valAxisHidden: true,
      chartexHistogramBinning: { binCount: 2 },
      series: [series({
        values: [1234.5, 2345.5, 3456.5, 4567.5, 5678.5], valFormatCode: '#,##0.0',
        seriesDataLabels: { ...labelled, formatCode: '0' },
      })],
    });
    const lines = (locale: string) => inLocale(locale, () => render(chart, { x: 0, y: 0, w: 110, h: 200 }).labels.map(entry => entry.text));
    const en = lines('en-US');
    const fr = lines('fr-FR');
    // The label is too wide for the chart and wraps between its two edges.
    expect(en).toContain('[1,234.5, ');
    expect(fr).toContain('[1\u202f234,5, ');
    expect(fr.map(line => Array.from(line).length)).toEqual(en.map(line => Array.from(line).length));
  });
});

// The flag applied to a label belongs to the list its text came from.
describe.skipIf(Boolean(process.env.CHART_CATEGORY_FIXTURE_OUT))('shared-list provenance per series', () => {
  it('only a series without its own list overrides the shared flag', async () => {
    const { sharedCategoriesNumeric } = await import('./category-spacing.js');
    // No own list: the series shares the shared list and may state its kind.
    expect(sharedCategoriesNumeric(undefined, { categoriesNumeric: true })).toBe(true);
    expect(sharedCategoriesNumeric(true, { categoriesNumeric: false })).toBeUndefined();
    expect(sharedCategoriesNumeric(true, {})).toBe(true);
    expect(sharedCategoriesNumeric(true, null)).toBe(true);
    // An own list (distinct, shorter or empty): its flag is about that list.
    expect(sharedCategoriesNumeric(undefined, { categories: ['7.5'], categoriesNumeric: true })).toBeUndefined();
    expect(sharedCategoriesNumeric(true, { categories: ['a'], categoriesNumeric: false })).toBe(true);
    expect(sharedCategoriesNumeric(undefined, { categories: [], categoriesNumeric: true })).toBeUndefined();
  });
});

describe.skipIf(Boolean(process.env.CHART_CATEGORY_FIXTURE_OUT))('visibility projection and shared-list overrides', () => {
  it('drops a series override when filtering leaves no shared list', async () => {
    const { applyPlotVisibleOnly } = await import('./source-visibility.js');
    const { selectedCategoriesNumeric, chartCategories, chartCategoriesNumeric } = await import('./category-spacing.js');
    const projected = applyPlotVisibleOnly(model({
      chartType: 'line', plotVisibleOnly: true,
      categories: ['1.5'], categoriesNumeric: true, categorySourceHidden: [true, false],
      series: [
        series({ values: [1, 2], sourceHidden: [true, true] }),
        series({ name: 'S2', values: [3, 4], categories: ['x', '2.3'] }),
        series({ name: 'S3', values: [5, 6], categoriesNumeric: true }),
      ],
    }));
    expect(projected.categories).toEqual([]);
    expect(projected.series.map(entry => entry.name)).toEqual(['S2', 'S3']);
    expect(projected.series[1].categoriesNumeric).toBeUndefined();
    // And the override is selection-based: it never attaches to a list other
    // than the chart's shared one, whatever the series still carries.
    const cats = chartCategories(projected);
    expect(cats).toEqual(['2.3']);
    expect(selectedCategoriesNumeric(projected, cats, chartCategoriesNumeric(projected), { categoriesNumeric: true }))
      .toBeUndefined();
    // A filtered but surviving shared list keeps the override.
    const kept = applyPlotVisibleOnly(model({
      chartType: 'line', plotVisibleOnly: true,
      categories: ['1.5', '2.5'], categorySourceHidden: [true, false],
      series: [series({ values: [1, 2] }), series({ name: 'S2', values: [5, 6], categoriesNumeric: true })],
    }));
    expect(kept.categories).toEqual(['2.5']);
    expect(kept.series[1].categoriesNumeric).toBe(true);
    expect(selectedCategoriesNumeric(kept, chartCategories(kept), chartCategoriesNumeric(kept), kept.series[1])).toBe(true);
  });
});
