// Classic charts ship by default, but their renderer is a large share of each
// format bundle that a document without charts never runs. It is therefore a
// lazily loaded chunk (classic-chart-module.ts), loaded once per realm:
//
// - preload: each format starts the load as soon as its parsed model shows a
//   chart (DOCX paint registry, PPTX slide, XLSX worksheet), so the fetch
//   overlaps layout and image preparation;
// - gate: every asynchronous paint entry whose page, slide or sheet holds a
//   chart awaits `ensureClassicChartRenderer()` before it touches the target,
//   so no frame is ever painted without its charts;
// - sync calls: the exports below keep the renderer's synchronous signatures.
//   They are valid only after the gate; a call before it is a library bug and
//   throws rather than painting a placeholder.
//
// Render workers are built as one self-contained module, so the bundler
// inlines this import there; the gate then costs one microtask. Node imports
// the emitted sibling chunk from the package directory.
import { onDemandModule } from '../internal/part-failures.js';

type ClassicChartModule = typeof import('./classic-chart-module.js');

const classicChart = /* @__PURE__ */ onDemandModule(() => import('./classic-chart-module.js'));

/** Start loading the chart renderer without waiting. A failed load is not
 * cached: the paint gate tries again and reports the error. @internal */
export function preloadClassicChartRenderer(): void {
  if (classicChart.loaded) return;
  classicChart.load().catch(() => undefined);
}

/** Resolve once the chart renderer is loaded; `undefined` (no wait) when it
 * already is, so steady-state frames stay synchronous. @internal */
export function ensureClassicChartRenderer(): Promise<unknown> | undefined {
  return classicChart.loaded ? undefined : classicChart.load();
}

function loadedClassicChart(): ClassicChartModule {
  const loaded = classicChart.loaded;
  if (!loaded) {
    throw new Error('[ooxml] classic chart renderer used before ensureClassicChartRenderer() resolved');
  }
  return loaded;
}

function deferred<K extends keyof ClassicChartModule>(name: K): ClassicChartModule[K] {
  return ((...args: unknown[]) =>
    (loadedClassicChart()[name] as (...input: unknown[]) => unknown)(...args)) as ClassicChartModule[K];
}

export const renderChart = /* @__PURE__ */ deferred('renderChart');
export const collectChartFillRenderedSizes = /* @__PURE__ */ deferred('collectChartFillRenderedSizes');
export const chartImageFillKey = /* @__PURE__ */ deferred('chartImageFillKey');
export const chartImageFillPixelTransform = /* @__PURE__ */ deferred('chartImageFillPixelTransform');
export const chartImageFillHostKey = /* @__PURE__ */ deferred('chartImageFillHostKey');
export const chartFillRenderedSize = /* @__PURE__ */ deferred('chartFillRenderedSize');
export const chartFillRenderedSizeKey = /* @__PURE__ */ deferred('chartFillRenderedSizeKey');
export const chartImageFillNeedsRenderedSize = /* @__PURE__ */ deferred('chartImageFillNeedsRenderedSize');
export const chartImageFillUsageSize = /* @__PURE__ */ deferred('chartImageFillUsageSize');
export const collectChartImageFillUsages = /* @__PURE__ */ deferred('collectChartImageFillUsages');
export const collectChartMarkerImageFills = /* @__PURE__ */ deferred('collectChartMarkerImageFills');

// Format paint paths make the calls below on every page, slide or sheet, with
// or without charts: an aggregate over no charts, the ceiling check of no
// prepared sources, and the lookup factory of an empty store. They are
// answered here without the chunk, each exactly as the renderer answers it
// (no charts collect no usages; a count of 0 is within every ceiling; the
// lookup is built on its first call, which only a chart paint makes).

export const collectChartImageFillUsagesForCharts: ClassicChartModule['collectChartImageFillUsagesForCharts'] =
  (charts, acceptUsage) => charts.length === 0
    ? []
    : loadedClassicChart().collectChartImageFillUsagesForCharts(charts, acceptUsage);

export const collectChartMarkerImageFillsForCharts: ClassicChartModule['collectChartMarkerImageFillsForCharts'] =
  (charts) => charts.length === 0 ? [] : loadedClassicChart().collectChartMarkerImageFillsForCharts(charts);

export const assertChartFillRenderedSizeCount: ClassicChartModule['assertChartFillRenderedSizeCount'] = (count) => {
  if (count !== 0) loadedClassicChart().assertChartFillRenderedSizeCount(count);
};

export const chartImageFillStoreLookup: ClassicChartModule['chartImageFillStoreLookup'] = (store, host, strict) => {
  let lookup: ReturnType<ClassicChartModule['chartImageFillStoreLookup']> | undefined;
  return (fill, occurrence) =>
    (lookup ??= loadedClassicChart().chartImageFillStoreLookup(store, host, strict))(fill, occurrence);
};
