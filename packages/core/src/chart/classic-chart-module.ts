// The classic (ECMA-376 §21.2) chart renderer's lazily loaded chunk. Formats
// never import this module: they reach it only through the dynamic import in
// classic-chart-runtime.ts, so documents without charts never fetch it.
//
// Everything a format calls on the chart graph is re-exported here — the
// paint itself and the picture-fill planning that runs before it. A module a
// format imported statically would pull the planning modules (style, legend,
// marker and plot-group resolution) back into every format bundle.
export {
  renderChart,
  collectChartFillRenderedSizes,
  assertChartFillRenderedSizeCount,
} from './renderer.js';
export {
  chartImageFillKey,
  chartImageFillPixelTransform,
  chartImageFillHostKey,
  chartFillRenderedSize,
  chartFillRenderedSizeKey,
  chartImageFillNeedsRenderedSize,
  chartImageFillStoreLookup,
  chartImageFillUsageSize,
  collectChartImageFillUsages,
  collectChartImageFillUsagesForCharts,
  collectChartMarkerImageFills,
  collectChartMarkerImageFillsForCharts,
} from './image-fill.js';
