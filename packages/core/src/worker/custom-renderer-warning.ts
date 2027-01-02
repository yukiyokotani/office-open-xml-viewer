import type {
  WorkerBuiltinRendererName, WorkerRendererDescriptors, WorkerRendererSources,
} from './renderer-module-contract';

/** Per renderer: what cannot cross, what worker mode does without it, and the
 * renderer to use instead. */
const MISSING: readonly (readonly [WorkerBuiltinRendererName, string, string, string])[] = [
  ['math', 'math renderer', 'equations will be skipped', 'math renderer from @silurus/ooxml/math'],
  ['threeD', '3-D chart renderer', 'charts use their 2-D family fallback', 'renderer from @silurus/ooxml/three-d'],
  ['regionMap', 'Region Map renderer', 'geospatial charts use the unsupported-chart placeholder', 'renderer from @silurus/ooxml/region-map'],
  ['chartEx', 'ChartEx renderer', 'ChartEx charts use the unsupported-chart placeholder', 'renderer from @silurus/ooxml/chart-ex'],
  ['tiff', 'TIFF codec', 'recognized TIFF images will use an unavailable-image placeholder', 'codec from @silurus/ooxml/tiff to display them'],
];

/**
 * Warn about each renderer of a worker-mode load that `descriptors` cannot
 * carry to the worker: functions do not cross it, and only the library's own
 * renderers have a descriptor.
 */
export function warnCustomWorkerRenderers(
  sources: WorkerRendererSources,
  descriptors: WorkerRendererDescriptors | null | undefined,
): void {
  for (const [name, label, effect, instead] of MISSING) {
    if (sources[name] && !descriptors?.[name]) {
      console.warn(`[ooxml] a custom ${label} cannot cross the worker boundary; ${effect} in mode: 'worker'. Use the ${instead}.`);
    }
  }
}
