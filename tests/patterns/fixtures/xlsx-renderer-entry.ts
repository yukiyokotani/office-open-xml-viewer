// Browser pattern tests drive the synchronous XLSX renderer directly; a sheet
// with a chart first loads the lazily loaded chart renderer, as the
// production paint entry does (core classic-chart-runtime).
export * from '../../../packages/xlsx/src/renderer.js';
export { ensureClassicChartRenderer } from '../../../packages/core/src/chart/classic-chart-runtime.js';
