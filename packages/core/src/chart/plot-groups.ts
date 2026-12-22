import type { ChartModel, ChartPlotGroup } from '../types/chart.js';
import { chartCategories } from './category-spacing.js';

export type ClassicPlotDispatch =
  | 'legacy' | 'bar-combo' | 'line-groups' | 'area-groups' | 'scatter-bubble'
  | 'mixed-bar' | 'mixed-area' | 'stock-line' | 'unsupported';

const THREE_D_GROUPS = new Set(['area3D', 'line3D', 'pie3D', 'bar3D', 'surface3D']);

function legacyTypeMatchesGroup(chartType: string, kind: ChartPlotGroup['kind']): boolean {
  if (kind === 'bar' || kind === 'bar3D') return chartType.includes('Bar');
  if (kind === 'line' || kind === 'line3D') return chartType.includes('Line');
  if (kind === 'area' || kind === 'area3D') return chartType.includes('Area');
  if (kind === 'pie' || kind === 'pie3D') return chartType === 'pie';
  if (kind === 'surface' || kind === 'surface3D') return chartType === 'surface'
    || chartType === 'surface3D';
  return chartType === kind;
}

/** Validate the compact contiguous-range contract before group planning.
 * Axis resolution is dispatch-specific: a small number of Office-authored
 * compatibility layouts deliberately retain an ambiguous same-side numeric
 * axis while their legacy renderer still has an exact primary/secondary route. */
function chartPlotGroupsAreValid(chart: ChartModel): boolean {
  if (chart.plotGroups == null) return true;
  let next = 0;
  for (const group of chart.plotGroups) {
    if (!Number.isSafeInteger(group.seriesStart) || group.seriesStart !== next
      || !Number.isSafeInteger(group.seriesCount) || group.seriesCount < 0
      || group.seriesCount > chart.series.length - next) return false;
    next += group.seriesCount;
  }
  return next === chart.series.length;
}

/** Build the one linear series-to-group lookup shared by paint preflights. */
export function indexChartPlotGroups(
  chart: ChartModel,
): Array<ChartPlotGroup | undefined> {
  const result = new Array<ChartPlotGroup | undefined>(chart.series.length);
  for (const group of chart.plotGroups ?? []) {
    const end = Math.min(chart.series.length, group.seriesStart + group.seriesCount);
    for (let index = group.seriesStart; index < end; index++) result[index] = group;
  }
  return result;
}

/** Canonical family token used by existing marker visibility rules while an
 * exact plot-group kind remains available separately for dispatch. */
export function markerChartTypeForPlotGroup(
  chartType: string,
  group: ChartPlotGroup | undefined,
): string {
  if (!group) return chartType;
  if (group.kind === 'bubble') return 'bubble';
  if (group.kind === 'line') {
    return group.grouping === 'percentStacked'
      ? 'stackedLinePct' : group.grouping === 'stacked' ? 'stackedLine' : 'line';
  }
  if (group.kind === 'area') {
    return group.grouping === 'percentStacked'
      ? 'stackedAreaPct' : group.grouping === 'stacked' ? 'stackedArea' : 'area';
  }
  return group.kind;
}

export function usesVisibleSecondaryLineCategories(
  chart: ChartModel,
  group: ChartPlotGroup | undefined,
): boolean {
  return group?.kind === 'line'
    && group.categoryAxis === 'secondary'
    && group.valueAxis === 'secondary'
    && chart.secondaryCatAxis != null
    && chart.secondaryCatAxis.hidden !== true
    && chart.secondaryCatAxis.dateAxis !== true
    // Excel control, #2368: maxMin puts a crosses=max secondary value axis
    // on the left, where the column/line painter cannot place this axis pair.
    && chart.secondaryCatAxis.orientation !== 'maxMin'
    && chart.secondaryValAxis != null;
}

/** Paint position of a group among the groups of its family in an
 * area/column/line mix: the secondary axis group covers the primary one. The
 * PowerPoint control exports show it for columns and lines whose primary group
 * is written first; for areas, and for a secondary group written first, it is
 * the same reading applied further. */
export function mixedGroupPaintRank(group: ChartPlotGroup | undefined): number {
  return group?.valueAxis === 'secondary' ? 1 : 0;
}

/** Legend entries keep the file order, except where area, column and line
 * groups share a plot that has a secondary axis: there they are listed area,
 * column, line. One PowerPoint control export reorders (column, area,
 * secondary line reads area, column, line); line, column, area on one axis
 * pair keeps the file order. Undecided: "any group on a secondary axis",
 * without the three families, explains every export too, because their
 * two-family charts are already written in that order. */
export function legendFollowsFamilyOrder(chart: ChartModel): boolean {
  const groups = (chart.plotGroups ?? []).filter(group => group.seriesCount > 0);
  return ['area', 'bar', 'line'].every(kind => groups.some(group => group.kind === kind))
    && groups.some(group => group.valueAxis === 'secondary');
}

/** Determine only the Office-observed/spec-safe mixed-family routing boundary.
 * `mixed-bar` and `mixed-area` use the column and area painters like
 * `bar-combo` and `area-groups`, with the rules of an area/column/line mix. */
export function classicPlotDispatch(chart: ChartModel): ClassicPlotDispatch {
  if (chart.plotGroups == null || chart.plotGroups.length <= 1) return 'legacy';
  if (!chartPlotGroupsAreValid(chart)) return 'unsupported';
  const groups = chart.plotGroups.filter(group => group.seriesCount > 0);
  if (groups.length === 0) return 'legacy';
  if (groups.length === 1) {
    return legacyTypeMatchesGroup(chart.chartType, groups[0].kind)
      ? 'legacy' : 'unsupported';
  }
  if (groups.some(group => group.categoryAxis === 'none' || group.valueAxis === 'none')) {
    return 'unsupported';
  }
  if (groups.some(group =>
    (group.categoryAxis === 'secondary' && chart.secondaryCatAxis == null)
    || (group.valueAxis === 'secondary' && chart.secondaryValAxis == null)
  )) return 'unsupported';
  // A deleted secondary category axis has no layout of its own: Excel draws
  // its group against the shared categories, and writes that axis beside the
  // primary one in every secondary-axis combo (bar, line or area on either
  // axis). Sharing needs one category mapping and a painter with a secondary
  // value scale:
  // - orientation: a reversed (maxMin) deleted axis reverses its bars or line
  //   and moves the secondary value axis (Excel 365); with reversed category
  //   axes a crosses="max" secondary value axis sits on the left (§21.2.3.8),
  //   which the painters do not place, so both must run minMax;
  // - the deleted axis spreads its own category count across the plot, and
  //   the shared painters take one count for every group, so every category
  //   series must carry the same count (group order does not matter: the
  //   model's categories come from the first series, whichever axis it uses);
  // - date axes keep their own date scales;
  // - crossBetween (§21.2.2.32) of each value axis places its categories
  //   between or on the tick marks;
  // - the horizontal bar painter has no secondary value axis.
  // A group on a deleted secondary category axis that cannot share is left
  // unsupported where sharing opened the route: a line or area group (those
  // routes accepted primary category axes only), and any group whose axis
  // was paired beside the primary one (`pairedBesidePrimary`), a form the
  // routes could not resolve before. A group on an axis resolved by position,
  // as before sharing existed, keeps the route that drew it then: the bar
  // groups of a bar-only scene and the bar group of a bar + area pair reached
  // the bar painter whatever their category axis (within those routes' own
  // bar-direction limits), and a placeholder there would lose a chart that
  // drew.
  const kinds = new Set(groups.map(group => group.kind));
  const barRoute = (kinds.size === 1 && kinds.has('bar'))
    || (groups.length === 2 && kinds.has('bar') && kinds.has('area'));
  const resolvedByPosition = chart.secondaryCatAxis?.pairedBesidePrimary !== true;
  const drawsUnshared = (group: ChartPlotGroup): boolean =>
    group.kind === 'scatter' || group.kind === 'bubble'
    || (group.kind === 'bar' && barRoute && resolvedByPosition);
  const primaryCategoryCount = chartCategories(chart).length;
  const horizontalBars = groups.some(group => group.kind === 'bar'
    && (group.barDirection ?? (chart.chartType.endsWith('H') ? 'bar' : 'col')) === 'bar');
  const sharesCategories = chart.secondaryCatAxis?.hidden === true
    && (chart.secondaryCatAxis.orientation ?? 'minMax') === 'minMax'
    && (chart.catAxisOrientation ?? 'minMax') === 'minMax'
    && chart.secondaryCatAxis.dateAxis !== true
    && chart.catAxisIsDate !== true
    && (chart.secondaryValAxis?.crossBetween ?? 'between')
      === (chart.catAxisCrossBetween ?? 'between')
    && !horizontalBars
    // A series without categories of its own (`categories` absent, which the
    // parser also emits for the first series) falls back to the chart's
    // categories (ChartSeries contract), so it carries their count.
    && groups.every(group => group.kind === 'scatter' || group.kind === 'bubble'
      || chart.series.slice(group.seriesStart, group.seriesStart + group.seriesCount)
        .every(series => (series.categories?.length
          ? series.categories.length : primaryCategoryCount) === primaryCategoryCount));
  if (chart.secondaryCatAxis?.hidden === true && !sharesCategories
    && groups.some(group => group.categoryAxis === 'secondary' && !drawsUnshared(group))) {
    return 'unsupported';
  }
  const onPrimaryCategories = (group: ChartPlotGroup): boolean =>
    group.categoryAxis === 'primary'
    || (group.categoryAxis === 'secondary' && sharesCategories);
  // In the observed Office control, Excel rewrote a 2-D plus 3-D group input
  // as one 3-D family, so mixed 2-D/3-D geometry is not inferred: two or more
  // populated groups that include a 3-D group fail closed. (Empty groups were
  // filtered above, and a single populated group is routed above.)
  if (groups.some(group => THREE_D_GROUPS.has(group.kind))) return 'unsupported';
  if (groups.length === 2 && groups[0].kind === 'bar' && groups[1].kind === 'scatter') {
    const [bar, scatter] = groups;
    const barSeries = chart.series.slice(bar.seriesStart, bar.seriesStart + bar.seriesCount);
    const scatterSeries = chart.series.slice(
      scatter.seriesStart, scatter.seriesStart + scatter.seriesCount,
    );
    // Office-authored range/dumbbell charts can contain two bottom numeric
    // axes: the horizontal bar value axis and the scatter X axis. Their axPos
    // values alone are ambiguous, but the exact group order, cross-axis pairs,
    // secondary series flags, and independent secondary X/Y models retain the
    // established legacy route without guessing either coordinate.
    if (bar.categoryAxis === 'primary'
      && (bar.valueAxis === 'primary' || bar.valueAxis === 'unresolved')
      && (scatter.categoryAxis === 'secondary' || scatter.categoryAxis === 'unresolved')
      && scatter.valueAxis === 'secondary'
      && chart.secondaryCatAxis != null && chart.secondaryValAxis != null
      && barSeries.every(series => series.useSecondaryAxis !== true)
      && scatterSeries.every(series => series.useSecondaryAxis === true)) {
      return 'bar-combo';
    }
    return 'unsupported';
  }
  if (groups.some(group => group.categoryAxis === 'unresolved'
    || group.valueAxis === 'unresolved' || group.seriesAxis === 'unresolved')) {
    return 'unsupported';
  }
  if (kinds.size === 1) {
    const kind = groups[0].kind;
    if (kind === 'line' || kind === 'area') {
      // Standalone line/area painters share one category scale across groups.
      // The independent visible secondary category scale is supported by the
      // mixed-family routes below.
      if (!groups.every(onPrimaryCategories)) return 'unsupported';
      return kind === 'line' ? 'line-groups' : 'area-groups';
    }
    if (kind === 'scatter' || kind === 'bubble') return 'scatter-bubble';
    if (kind === 'bar') {
      const fallbackDirection = chart.chartType.endsWith('H') ? 'bar' : 'col';
      const directions = new Set(groups.map(group => group.barDirection ?? fallbackDirection));
      if (directions.size > 1 && (groups.length !== 2 || groups.some(group =>
        group.categoryAxis !== 'primary' || group.valueAxis !== 'primary'
      ))) return 'unsupported';
      return 'bar-combo';
    }
    return 'unsupported';
  }
  if (groups.length === 2 && kinds.has('bar') && kinds.has('area')) {
    const overlay = groups.find(group => group.kind === 'line' || group.kind === 'area');
    if (overlay == null || !onPrimaryCategories(overlay)) return 'unsupported';
    return 'bar-combo';
  }
  if (groups.length === 2 && groups[0].kind === 'area' && groups[1].kind === 'line'
    && groups.every(onPrimaryCategories)
    && (groups[1].grouping ?? 'standard') === 'standard') {
    return 'area-groups';
  }
  if (kinds.size === 2 && kinds.has('bar') && kinds.has('line')) {
    const barGroups = groups.filter(group => group.kind === 'bar');
    const lineGroups = groups.filter(group => group.kind === 'line');
    const fallbackDirection = chart.chartType.endsWith('H') ? 'bar' : 'col';
    const directions = new Set(
      barGroups.map(group => group.barDirection ?? fallbackDirection),
    );
    const hasIndependentLineCategories = directions.has('col')
      && barGroups.every(onPrimaryCategories)
      && usesVisibleSecondaryLineCategories(chart, lineGroups[0]);
    // A single line group can share the column categories or use its own
    // visible secondary category/value pair. Secondary date axes require a
    // calendar scale, and horizontal bars have no independent line geometry.
    if (barGroups.length <= 2 && lineGroups.length === 1 && groups.length <= 3
      && directions.size === 1
      && (groups.every(onPrimaryCategories) || hasIndependentLineCategories)) {
      return 'bar-combo';
    }
  }
  // Every other mix of area, column and line groups, in any file order and
  // on either value axis. PowerPoint control exports: areas are painted
  // first, then columns, then lines, whatever the file order and axes; each
  // group stacks by itself. `mixedGroupPaintRank` orders the groups of one
  // family. Outside the rule:
  // - horizontal bars, whose painter has no line or area geometry;
  // - a column or area group on a visible secondary category axis: only the
  //   line overlay has its own category scale (no control yet);
  // - columns with crossBetween="midCat": the column painter puts all three
  //   families at the centers of whole category bands, while midCat asks for
  //   points on the tick marks (no control yet for where columns then go).
  if ([...kinds].every(kind => kind === 'bar' || kind === 'area' || kind === 'line')) {
    if (horizontalBars || (kinds.has('bar') && chart.catAxisCrossBetween === 'midCat')
      || !groups.every(group => onPrimaryCategories(group)
        || usesVisibleSecondaryLineCategories(chart, group))) return 'unsupported';
    return kinds.has('bar') || !groups.every(onPrimaryCategories) ? 'mixed-bar' : 'mixed-area';
  }
  if ([...kinds].every(kind => kind === 'scatter' || kind === 'bubble')) {
    if (groups.length > 2) return 'unsupported';
    return 'scatter-bubble';
  }
  if (groups.length === 2 && groups[0].kind === 'stock' && groups[1].kind === 'line'
    && (groups[0].seriesCount === 3 || groups[0].seriesCount === 4)
    && (groups[1].grouping == null || groups[1].grouping === 'standard')
    && groups.every(group => group.categoryAxis === 'primary'
      && group.valueAxis === 'primary')) {
    return 'stock-line';
  }
  return 'unsupported';
}
