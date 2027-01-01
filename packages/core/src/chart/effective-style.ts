import type {
  ChartExElementStyle,
  ChartLabelBox,
  ChartModel,
  ChartStyleRole,
} from '../types/chart.js';
import { canvasLineJoin } from '../draw/line-join';

const TEXT_GEOMETRY_KEYS = [
  'fontSizeHpt', 'fontBold', 'fontItalic', 'fontFace', 'fontLanguage',
  'fontBaseline', 'textRotation',
  'textWrap', 'textVerticalAnchor', 'textVerticalMode', 'textLInsEmu',
  'textTInsEmu', 'textRInsEmu', 'textBInsEmu', 'textBodyAuthored',
] as const satisfies ReadonlyArray<keyof ChartExElementStyle>;

const TEXT_PAINT_KEYS = [
  'fontColor', 'fontColors', 'fontColorIndex', 'fontFormattingIndices',
  'fontPaintAuthored', 'fontHidden',
] as const satisfies ReadonlyArray<keyof ChartExElementStyle>;

const FILL_KEYS = [
  'fillPaints', 'fillColors', 'fillHidden', 'fillPaintAuthored',
  'fillNoStyle', 'fillColorIndex', 'fillFormattingIndices',
  'fillSemanticFallbackIndices',
] as const satisfies ReadonlyArray<keyof ChartExElementStyle>;

const LINE_PAINT_KEYS = [
  'lineColors', 'linePaints', 'linePaintAuthored', 'lineHidden',
  'lineNoStyle',
  'lineColorIndex', 'lineFormattingIndices',
  'lineSemanticFallbackIndices',
] as const satisfies ReadonlyArray<keyof ChartExElementStyle>;

const MODIFIER_KEYS = [
  'shapePropertiesPresent', 'allowNoFillOverride', 'allowNoLineOverride',
] as const satisfies ReadonlyArray<keyof ChartExElementStyle>;

const LINE_GEOMETRY_KEYS = [
  'lineWidthEmu', 'lineCap', 'lineJoin', 'lineCompound',
] as const satisfies ReadonlyArray<keyof ChartExElementStyle>;

const LINE_DASH_KEYS = [
  'lineDash', 'lineDashAuthored', 'lineCustomDash',
] as const satisfies ReadonlyArray<keyof ChartExElementStyle>;

export type ChartDashStyle = Pick<
  ChartExElementStyle,
  'lineDash' | 'lineDashAuthored' | 'lineCustomDash'
>;

interface ChartStyleIndexCache {
  series: WeakMap<object, number>;
  groupBySeries: Int32Array;
}

let activeChartStyleIndexCaches: WeakMap<ChartModel, ChartStyleIndexCache> | undefined;

/** Scope source-series/group indexes to one synchronous render. The public
 * model may be mutated and reused by an application between render calls. */
export function withChartStyleIndexCache<T>(run: () => T): T {
  if (activeChartStyleIndexCaches) return run();
  activeChartStyleIndexCaches = new WeakMap();
  try {
    return run();
  } finally {
    activeChartStyleIndexCaches = undefined;
  }
}

function chartStyleIndexCache(chart: ChartModel): ChartStyleIndexCache {
  const cached = activeChartStyleIndexCaches?.get(chart);
  if (cached) return cached;
  const series = new WeakMap<object, number>();
  for (let index = 0; index < chart.series.length; index++) {
    series.set(chart.series[index]!, index);
  }
  const groupBySeries = new Int32Array(chart.series.length);
  groupBySeries.fill(-1);
  for (let groupIndex = 0; groupIndex < (chart.plotGroups?.length ?? 0); groupIndex++) {
    const group = chart.plotGroups![groupIndex]!;
    const end = Math.min(chart.series.length, group.seriesStart + group.seriesCount);
    for (let index = Math.max(0, group.seriesStart); index < end; index++) {
      groupBySeries[index] = groupIndex;
    }
  }
  const result = { series, groupBySeries };
  activeChartStyleIndexCaches?.set(chart, result);
  return result;
}

/** O(1) source-series lookup shared by per-datum style hot paths. */
export function chartSeriesSourceIndex(
  chart: ChartModel,
  series: ChartModel['series'][number],
  fallback = -1,
): number {
  return chartStyleIndexCache(chart).series.get(series) ?? fallback;
}

function chartStyleGroupIndex(chart: ChartModel, seriesIndex: number): number {
  return seriesIndex >= 0 && seriesIndex < chart.series.length
    ? chartStyleIndexCache(chart).groupBySeries[seriesIndex] ?? -1
    : -1;
}

/** O(1) owning plot-group lookup after one bounded chart indexing pass. */
export function chartPlotGroupForSeries(
  chart: ChartModel,
  seriesIndex: number,
): NonNullable<ChartModel['plotGroups']>[number] | undefined {
  const groupIndex = chartStyleGroupIndex(chart, seriesIndex);
  return groupIndex >= 0 ? chart.plotGroups?.[groupIndex] : undefined;
}

/** Select DrawingML dash as one atomic choice. A preset and custom dash cannot
 * inherit independently across direct, linked, and numeric layers. */
export function chartStyleDashChoice(
  ...layers: Array<ChartDashStyle | null | undefined>
): ChartDashStyle | undefined {
  for (const layer of layers) {
    if (layer != null && (layer.lineDashAuthored === true
      || layer.lineDash != null || layer.lineCustomDash != null)) return layer;
  }
  return undefined;
}

const EFFECT_KEYS = [
  'shadows', 'innerShadows', 'glows', 'softEdges', 'reflections',
  'effectAuthored', 'effectNoStyle', 'effectUnsupported',
  'effectFormattingIndices', 'effectColorIndex',
] as const satisfies ReadonlyArray<keyof ChartExElementStyle>;

function copyPresent(
  target: ChartExElementStyle,
  source: ChartExElementStyle | null | undefined,
  keys: ReadonlyArray<keyof ChartExElementStyle>,
): void {
  if (!source) return;
  const targetRecord = target as Record<string, unknown>;
  const sourceRecord = source as Record<string, unknown>;
  for (const key of keys) {
    const value = sourceRecord[key];
    if (value !== undefined && value !== null) targetRecord[key] = value;
  }
}

function hasPresent(
  style: ChartExElementStyle,
  keys: ReadonlyArray<keyof ChartExElementStyle>,
): boolean {
  const record = style as Record<string, unknown>;
  return keys.some(key => record[key] !== undefined && record[key] !== null);
}

/**
 * Compose one linked Office 2013+ Chart Style role over its ECMA-376 numeric
 * style fallback. Fill, line, effect, and text are independent style components:
 * omitting a component preserves the numeric default, an explicit no-fill
 * suppresses it, and the linked `NoStyle` sentinel falls through to it.
 */
export function effectiveChartStyleRole(
  numeric: ChartExElementStyle | null | undefined,
  linked: ChartExElementStyle | null | undefined,
): ChartExElementStyle | undefined {
  if (!numeric) return linked ?? undefined;
  if (!linked) return numeric;

  const effective: ChartExElementStyle = {};
  // Text typography inherits property-by-property, but text paint is an
  // atomic DrawingML choice. An authored linked noFill or unresolved paint
  // must not expose a less-specific numeric font color.
  copyPresent(effective, numeric, TEXT_GEOMETRY_KEYS);
  copyPresent(effective, linked, TEXT_GEOMETRY_KEYS);
  copyPresent(effective, numeric, TEXT_PAINT_KEYS);
  if (hasPresent(linked, TEXT_PAINT_KEYS)) {
    for (const key of TEXT_PAINT_KEYS) delete (effective as Record<string, unknown>)[key];
    copyPresent(effective, linked, TEXT_PAINT_KEYS);
  }

  copyPresent(effective, numeric, FILL_KEYS);
  if (linked.fillNoStyle !== true && hasPresent(linked, FILL_KEYS)) {
    for (const key of FILL_KEYS) delete (effective as Record<string, unknown>)[key];
    copyPresent(effective, linked, FILL_KEYS);
  }

  copyPresent(effective, numeric, LINE_PAINT_KEYS);
  copyPresent(effective, numeric, LINE_GEOMETRY_KEYS);
  copyPresent(effective, numeric, LINE_DASH_KEYS);
  if (linked.lineNoStyle !== true) {
    // Line paint is one DrawingML choice. A linked paint atomically replaces
    // the numeric one; NoStyle leaves numeric paint intact.
    if (hasPresent(linked, LINE_PAINT_KEYS)) {
      for (const key of LINE_PAINT_KEYS) delete (effective as Record<string, unknown>)[key];
      copyPresent(effective, linked, LINE_PAINT_KEYS);
    }
  }
  // Width/dash/cap/join are independent from paint. In particular, an
  // lnRef idx=0 role may still carry local a:ln geometry which must overlay
  // numeric geometry while its paint falls through.
  copyPresent(effective, linked, LINE_GEOMETRY_KEYS);
  if (hasPresent(linked, LINE_DASH_KEYS)) {
    for (const key of LINE_DASH_KEYS) delete (effective as Record<string, unknown>)[key];
    copyPresent(effective, linked, LINE_DASH_KEYS);
  }

  copyPresent(effective, numeric, EFFECT_KEYS);
  if (linked.effectNoStyle !== true && hasPresent(linked, EFFECT_KEYS)) {
    // An authored empty list and an unsupported concrete recipe both clear a
    // numeric effect. Only linked effectRef idx=0 (`effectNoStyle`) falls
    // through. This is deliberately a whole-component replacement: unlike a
    // fill or line, CT_EffectList is an ordered composite recipe rather than a
    // bag of independently inherited effect children.
    for (const key of EFFECT_KEYS) delete (effective as Record<string, unknown>)[key];
    copyPresent(effective, linked, EFFECT_KEYS);
  }

  // CT_StyleEntry modifiers belong to the linked role itself, not to any one
  // fill/line/effect atom. Preserve them independently so the renderer can
  // decide whether a local spPr is allowed to replace an absent linked atom.
  copyPresent(effective, linked, MODIFIER_KEYS);

  return effective;
}

/**
 * Linked Chart Style data roles that classic series never consume.
 * Observed in Office: PowerPoint showed identical paint with and without
 * linked fill/line/width/`phClr` recipes for horizontal bar, stacked column,
 * area, pie, doughnut, scatter, bubble, radar, stock (high-low-close, so
 * `hiLoLine`), filled surface, 3-D column and column+line combination; Excel,
 * Word and PowerPoint agree for clustered column and standard line.
 * `upBar`, `downBar` and `dataPointWireframe` were NOT measured (no open-close
 * stock, up/down-bar or wireframe-surface control), and neither were the
 * effects of these roles nor any Chart Colors influence on classic series
 * paint through them: the rule is extended to all of these without direct
 * evidence. The whole role is dropped so no residue (for example an
 * `effectRef idx=0` sentinel) can gate direct formatting; paint then comes
 * from direct formatting over the numeric `c:style` role only. Every other
 * role (data labels, axes, gridlines, chart/plot area, legend, title,
 * trendline, error bars, drop lines, series lines, data table) is unmeasured
 * and keeps the linked-over-numeric cascade. ChartEx has no numeric layer and
 * keeps its linked roles.
 */
const CLASSIC_INERT_LINKED_ROLES = [
  'dataPoint', 'dataPoint3D', 'dataPointLine', 'dataPointMarker',
  'dataPointWireframe', 'upBar', 'downBar', 'hiLoLine',
] as const satisfies ReadonlyArray<ChartStyleRole>;

/**
 * `chartType` values produced only by the ChartEx (`cx:`) parser: the
 * MS-ODRAWXML §2.24.4.19 series layouts plus the semantic families the parser
 * derives from `clusteredColumn` (histogram, Pareto). The chart type is the
 * file-format discriminator: optional model layers (the numeric role table,
 * plot groups, the historical `chartex*Style` adapter aliases) may be absent
 * from a hand-built classic model or present on an adapted one, so none of
 * them can decide whether linked data roles are consumed.
 */
const CHARTEX_CHART_TYPES: ReadonlySet<string> = new Set([
  'boxWhisker', 'clusteredColumn', 'funnel', 'histogram', 'pareto',
  'paretoLine', 'regionMap', 'sunburst', 'treemap', 'waterfall',
]);

/**
 * Marks a ChartEx model that a ChartEx family hands to a classic painter under
 * a classic `chartType` (for example a histogram drawn as `clusteredBar`). A
 * symbol key survives object spread but is not part of the public model, so a
 * classic model can never acquire it from parsed or hand-built data.
 */
const CHARTEX_DELEGATE: unique symbol = Symbol('chartExDelegate');

/** Re-type a ChartEx model for a shared classic painter without losing its
 * file format: the painters still apply the ChartEx direct-format cascade. */
export function chartExDelegateModel(chart: ChartModel, over: Partial<ChartModel>): ChartModel {
  return { ...chart, ...over, [CHARTEX_DELEGATE]: true } as ChartModel;
}

/** A ChartEx model, or one delegated from a ChartEx family. Every other chart
 * type is classic (`c:`), including a future ChartEx layout that the parser
 * keeps verbatim and fail-closes. */
export function chartModelIsChartEx(chart: ChartModel): boolean {
  return CHARTEX_CHART_TYPES.has(chart.chartType)
    || (chart as { [CHARTEX_DELEGATE]?: true })[CHARTEX_DELEGATE] === true;
}

/** The join of a chart's own frames: chart area, plot area and legend. Those of
 * a ChartEx chart are mitred like its other lines (resolveChartExLineChain). */
export function chartFrameLineJoin(chart: ChartModel, join: string | null | undefined): CanvasLineJoin {
  return canvasLineJoin(join ?? (chartModelIsChartEx(chart) ? 'miter' : null));
}

/** The frame of a title or data label, with the join of the chart's own frames
 * ({@link chartFrameLineJoin}) where it states none. No Office PDF shows such a
 * frame of a ChartEx chart. */
export function chartLabelFrame<Box extends ChartLabelBox | undefined>(chartEx: boolean, box: Box): Box {
  return chartEx && box && box.borderJoin == null ? { ...box, borderJoin: 'miter' } : box;
}

function withoutInertLinkedRoles(
  linked: Partial<Record<ChartStyleRole, ChartExElementStyle>> | null | undefined,
): Partial<Record<ChartStyleRole, ChartExElementStyle>> | null | undefined {
  if (!linked) return linked;
  const result = { ...linked };
  for (const role of CLASSIC_INERT_LINKED_ROLES) delete result[role];
  return result;
}

/** Materialize the renderer-facing role table without losing source layers. */
export function withEffectiveChartStyleRoles(chart: ChartModel): ChartModel {
  const numeric = chart.classicChartStyleRoles;
  const classic = !chartModelIsChartEx(chart);
  const rawLinked = chart.linkedChartStyleRoles ?? chart.chartStyleRoles;
  // Every shared painter reads these tables and the `chartex*Style` adapter
  // aliases, so removing the inert linked data roles here covers the
  // renderer, the image preflight and the paint budgets with one decision.
  const linked = classic ? withoutInertLinkedRoles(rawLinked) : rawLinked;
  if (!numeric) {
    if (!classic) return chart;
    // No numeric layer: the linked table minus its inert data roles is the
    // effective table. The legacy `chartex*Style` adapter aliases may still
    // hold the raw linked role, and shared painters fall back to them, so the
    // inert ones are cleared too.
    return {
      ...chart,
      linkedChartStyleRoles: withoutInertLinkedRoles(chart.linkedChartStyleRoles),
      chartStyleRoles: withoutInertLinkedRoles(chart.chartStyleRoles),
      chartexDataPointStyle: undefined,
      chartexDataPointLineStyle: undefined,
      chartexDataPointMarkerStyle: undefined,
    };
  }

  const roleNames = new Set<ChartStyleRole>([
    ...Object.keys(numeric) as ChartStyleRole[],
    ...Object.keys(linked ?? {}) as ChartStyleRole[],
  ]);
  const roles: Partial<Record<ChartStyleRole, ChartExElementStyle>> = {};
  for (const role of roleNames) {
    const effective = effectiveChartStyleRole(numeric[role], linked?.[role]);
    if (effective) roles[role] = effective;
  }
  const pointRoles: Partial<Record<ChartStyleRole, ChartExElementStyle>> = {};
  for (const role of ['dataPoint', 'dataPoint3D', 'dataPointLine', 'dataPointMarker'] as const) {
    const effective = effectiveChartStyleRole(
      chart.classicVaryingPointChartStyleRoles?.[role] ?? numeric[role],
      linked?.[role],
    );
    if (effective) pointRoles[role] = effective;
  }
  const pointRolesByGroup = chart.classicVaryingPointChartStyleRolesByGroup?.map(
    (groupRoles) => {
      if (!groupRoles) return null;
      const effectiveGroup: Partial<Record<ChartStyleRole, ChartExElementStyle>> = {};
      for (const role of ['dataPoint', 'dataPoint3D', 'dataPointLine', 'dataPointMarker'] as const) {
        const effective = effectiveChartStyleRole(
          groupRoles[role], linked?.[role],
        );
        if (effective) effectiveGroup[role] = effective;
      }
      return effectiveGroup;
    },
  );

  // Classic families share the same mark painters as ChartEx. These aliases
  // are renderer adapters only; the two source layers remain separately
  // available on the model for precedence and diagnostics.
  return {
    ...chart,
    linkedChartStyleRoles: linked,
    chartStyleRoles: roles,
    varyingPointChartStyleRoles: Object.keys(pointRoles).length > 0 ? pointRoles : undefined,
    varyingPointChartStyleRolesByGroup: pointRolesByGroup,
    // A classic chart may already carry the raw linked role in these legacy
    // ChartEx-named adapter fields.  Once a numeric classic style exists the
    // adapters must point at the linked-over-numeric result, otherwise a raw
    // partial/NoStyle role bypasses the numeric fallback in shared painters.
    // ChartEx models have no classic role table and returned above.
    chartexDataPointStyle: roles.dataPoint,
    chartexDataPointLineStyle: roles.dataPointLine,
    chartexSeriesLineStyle: roles.seriesLine,
    chartexDataPointMarkerStyle: roles.dataPointMarker,
  };
}

/**
 * Return the raw Office 2013+ Chart Style role which owns CT_StyleEntry
 * modifiers.  The renderer-facing role table may already be linked-over-
 * numeric, so it cannot answer whether an authored noFill/no-line is allowed
 * to replace the linked role.  Numeric-only classic styles deliberately
 * return undefined here: their paint remains directly replaceable.
 */
export function rawLinkedChartStyleRole(
  chart: ChartModel,
  role: ChartStyleRole,
): ChartExElementStyle | undefined {
  return chart.linkedChartStyleRoles?.[role]
    ?? (chart.classicChartStyleRoles == null
      ? chart.chartStyleRoles?.[role]
      : undefined);
}

/** Whether the classic plot group that owns one flattened series uses the
 * point formatting-index domain from ECMA-376 §21.2.3.46 Table 6. The flag is
 * the group's own, but outside the pie families Word, PowerPoint and Excel obey
 * it only when the series is the only one of the whole chart: a combination of
 * two one-series groups keeps one colour and one legend entry per series. */
export function chartSeriesVariesByPoint(chart: ChartModel, seriesIndex: number): boolean {
  const group = chartPlotGroupForSeries(chart, seriesIndex);
  if (group) {
    if (group.kind === 'pie' || group.kind === 'pie3D'
      || group.kind === 'doughnut' || group.kind === 'ofPie') {
      return group.varyColors !== false;
    }
    if (group.kind === 'bubble') {
      return chart.series.length === 1 && group.varyColors !== false;
    }
    if (group.kind === 'line' || group.kind === 'scatter') {
      return chart.series.length === 1 && group.varyColors === true;
    }
    if (group.kind === 'radar') {
      // Excel uses point formatting for lone standard/marker radar series,
      // but a filled radar remains one series-owned polygon even when
      // c:varyColors=1. This was checked with Office-produced true/false
      // counterexamples; applying point roles to the fill would invent a
      // meaning the classic chart model cannot paint.
      return group.radarStyle !== 'filled'
        && chart.series.length === 1 && group.varyColors === true;
    }
    return (group.kind === 'bar' || group.kind === 'bar3D')
      && chart.series.length === 1 && group.varyColors === true;
  }
  // Backward compatibility for hand-built ChartModel values that predate
  // plotGroups. Parsed OOXML always takes the bounded ownership path above.
  return chart.chartType === 'pie' || chart.chartType === 'pie3D'
    || chart.chartType === 'doughnut' || chart.chartType === 'ofPie'
    ? chart.varyColors !== false
    : chart.chartType === 'bubble'
      ? chart.series.length === 1 && chart.varyColors !== false
    : chart.varyColors === true && chart.series.length === 1
      && (chart.chartType.includes('Bar')
        || chart.chartType === 'line' || chart.chartType === 'stackedLine'
        || chart.chartType === 'stackedLinePct' || chart.chartType === 'scatter'
        || (chart.chartType === 'radar' && chart.radarStyle !== 'filled'));
}

/** Select the effective data-point role in its owning formatting-index domain. */
export function chartDataPointStyleRole(
  chart: ChartModel,
  role: 'dataPoint' | 'dataPoint3D' | 'dataPointLine' | 'dataPointMarker',
  seriesIndex: number,
): ChartExElementStyle | undefined {
  if (!chartSeriesVariesByPoint(chart, seriesIndex)) return chart.chartStyleRoles?.[role];
  const groupIndex = chartStyleGroupIndex(chart, seriesIndex);
  const groupRoles = groupIndex >= 0
    ? chart.varyingPointChartStyleRolesByGroup?.[groupIndex]
    : undefined;
  if (groupRoles != null) return groupRoles[role];
  return chart.varyingPointChartStyleRoles?.[role] ?? chart.chartStyleRoles?.[role];
}
