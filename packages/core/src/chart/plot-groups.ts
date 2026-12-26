import type { ChartModel, ChartPlotGroup } from '../types/chart.js';
import { isCrossBetween } from './axis-style.js';
import { chartCategories } from './category-spacing.js';

export type ClassicPlotDispatch =
  | 'legacy' | 'bar-combo' | 'line-groups' | 'area-groups' | 'scatter-bubble'
  | 'mixed-bar' | 'mixed-area' | 'bar-pair' | 'stock-line' | 'unsupported';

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

const barsAreHorizontal = (chart: ChartModel, group: ChartPlotGroup): boolean =>
  (group.barDirection ?? (chart.chartType.endsWith('H') ? 'bar' : 'col')) === 'bar';

/** PowerPoint control exports (two-axis-titles-r1, chart-2332-columns2): columns
 * of any grouping on the second axis pair keep their own categories, gap and
 * overlap beside columns on the first pair, also with a line on either pair. No
 * control has an area, dates, a reversed first category axis or no columns on
 * the first pair. */
const columnsStandOnTwoAxisPairs = (chart: ChartModel): boolean => {
  const groups = chart.plotGroups?.filter(group => group.seriesCount > 0) ?? [];
  return chart.catAxisIsDate !== true && chart.catAxisOrientation !== 'maxMin'
    && groups.every(group => group.kind === 'line' || (group.kind === 'bar' && !barsAreHorizontal(chart, group)))
    && groups.some(group => group.kind === 'bar' && group.categoryAxis === 'primary');
};

/** Whether a group has a category scale of its own. PowerPoint control export:
 * an area hangs from a secondary category axis that crosses at the maximum.
 * No control has a stacked area there. */
export function usesVisibleSecondaryCategories(
  chart: ChartModel,
  group: ChartPlotGroup | undefined,
): boolean {
  return (group?.kind === 'line'
      || (group?.kind === 'bar' && columnsStandOnTwoAxisPairs(chart))
      || (group?.kind === 'area' && (group.grouping ?? 'standard') === 'standard'))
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

/** Legend entries keep the file order while all groups share one category axis,
 * also with a second value axis on it. With a group on a second axis pair they
 * are listed area, column, line, in file order within a family. The bars of the
 * primary axis pair come before those of a second one: horizontal bars, also on
 * one category axis, and columns on a visible second category axis. Word,
 * PowerPoint and Excel control exports; the file order of horizontal bars beside
 * a line on one category axis is not measured. LibreOffice lists the families in
 * this order for a second value axis alone; a group of OpenDocument has no axis
 * ids. */
export function legendFollowsFamilyOrder(chart: ChartModel): boolean {
  const groups = (chart.plotGroups ?? []).filter(group => group.seriesCount > 0);
  return groups.every(({ kind }) => kind === 'area' || kind === 'bar' || kind === 'line')
    && groups.some(group => group.valueAxis === 'secondary'
      && (group.categoryAxis !== 'primary' || group.barDirection === 'bar' || !group.axisIds));
}

/** Whether the lines over horizontal bars can be painted. PowerPoint control
 * exports: a line keeps upright axes of its own, categories across the plot
 * width and values up its height. On the primary axes its values use the scale
 * of the bars, whose axes alone are drawn: reversed categories run from right
 * to left, reversed values downward, and midCat takes the first and last point
 * to the edges of the plot (PDFs of Word and PowerPoint). Dates are inferred from
 * the categories. On secondary axes with deleted categories its value axis
 * stands at the right (`crosses="max"`). No control covers another place of
 * that axis, reversed values or midCat beside it, or a third family. */
export function drawsLinesOverHorizontalBars(chart: ChartModel): boolean {
  const axis = chart.secondaryValAxis;
  const groups = chart.plotGroups?.filter(group => group.seriesCount > 0) ?? [];
  return groups.length > 0
    && groups.every(({ kind, categoryAxis, valueAxis }) =>
      (kind === 'bar' || kind === 'line') && categoryAxis === valueAxis
      && (valueAxis === 'primary' || (kind === 'line' && valueAxis === 'secondary'
        && isCrossBetween(chart) && chart.valAxisOrientation !== 'maxMin' && chart.catAxisIsDate !== true
        && axis?.crosses === 'max' && axis.orientation !== 'maxMin' && axis.crossBetween !== 'midCat')));
}

/** Whether every group is horizontal bars and some hang from a second value axis:
 * each axis pair then paints its bars, categories and values by itself, the
 * second one over the first. Word, PowerPoint and Excel control exports of two
 * pairs and of two value axes on one category axis. No control has date axes, or
 * a deleted value axis between percent and other values, whose bars go to the
 * other scale. */
function drawsHorizontalBarPairs(chart: ChartModel, groups: readonly ChartPlotGroup[]): boolean {
  const percent = groups.filter(group => group.grouping === 'percentStacked').length;
  return groups.every(({ kind, barDirection, categoryAxis, valueAxis }) =>
    kind === 'bar' && barDirection === 'bar' && (valueAxis === 'primary' || valueAxis === 'secondary')
      && (categoryAxis === 'primary' || categoryAxis === valueAxis))
    && new Set(groups.map(group => group.valueAxis)).size === 2
    && new Set(groups.map(group => group.categoryAxis + group.valueAxis)).size === 2
    && chart.catAxisIsDate !== true && chart.secondaryCatAxis?.dateAxis !== true
    && (percent === 0 || percent === groups.length
      || (!chart.valAxisHidden && chart.secondaryValAxis?.hidden !== true));
}

/** An automatic category axis takes the dates of all its series only if they agree;
 * no control has a deleted second axis over other dates beside one. */
function automaticDatesAreShared(chart: ChartModel): boolean {
  return chart.catAxisAutoType !== true || chart.series.every(({ categories }) => !categories?.length
    || categories.length === chart.categories.length && categories.every((date, index) => date === chart.categories[index]));
}

/** Determine only the Office-observed/spec-safe mixed-family routing boundary.
 * `mixed-bar` and `mixed-area` use the column and area painters like
 * `bar-combo` and `area-groups`, with the rules of an area/column/line mix. */
export function classicPlotDispatch(chart: ChartModel): ClassicPlotDispatch {
  if (chart.plotGroups == null || chart.plotGroups.length <= 1) return 'legacy';
  if (!chartPlotGroupsAreValid(chart)) return 'unsupported';
  const groups = chart.plotGroups.filter(group => group.seriesCount > 0);
  if (groups.length === 0) return 'legacy';
  // The series of the other groups are hidden. A group of another family than the
  // chart's type is routed below by its own.
  if (groups.length === 1 && legacyTypeMatchesGroup(chart.chartType, groups[0].kind)) return 'legacy';
  if (groups.some(group => group.categoryAxis === 'none' || group.valueAxis === 'none')) {
    return 'unsupported';
  }
  if (groups.some(group =>
    (group.categoryAxis === 'secondary' && chart.secondaryCatAxis == null)
    || (group.valueAxis === 'secondary' && chart.secondaryValAxis == null)
  )) return 'unsupported';
  if (drawsHorizontalBarPairs(chart, groups)) return 'bar-pair';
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
  // - dates: the points stand on the dates of the first axis, in the order of the
  //   file, whatever dates or type the deleted one has (chart 10 of the PowerPoint
  //   control export date-order-review-r1, charts 71 and 73 of auto-date-r1, chart
  //   11 of the Excel one gap3-updown);
  // - horizontal bars on two axis pairs are painted before; beside another
  //   family only a line over them has secondary axes
  //   (`drawsLinesOverHorizontalBars`).
  // crossBetween (§21.2.2.32) of the secondary value axis is ignored: a midCat
  // area over `between` columns keeps their bands (PowerPoint control export).
  // The reverse, a `between` group over a midCat primary axis, is inferred.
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
  const horizontalBars = groups.some(group => group.kind === 'bar' && barsAreHorizontal(chart, group));
  const sharesCategories = chart.secondaryCatAxis?.hidden === true
    && (chart.secondaryCatAxis.orientation ?? 'minMax') === 'minMax'
    && (chart.catAxisOrientation ?? 'minMax') === 'minMax'
    && (chart.catAxisIsDate !== true || automaticDatesAreShared(chart))
    && (!horizontalBars || drawsLinesOverHorizontalBars(chart))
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
  // A visible axis paired beside the primary one has a label row of its own, for
  // the groups with a category scale of their own (control chart-2332-trend3).
  if (!resolvedByPosition && chart.secondaryCatAxis?.hidden !== true
    && groups.some(group => group.categoryAxis === 'secondary'
      && !usesVisibleSecondaryCategories(chart, group))) return 'unsupported';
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
  // The bar painter has one value scale for horizontal bars. A group of another
  // family on a secondary value axis would be read off the primary one, or be left out if
  // it is a line.
  if (horizontalBars && groups.some(group => group.valueAxis === 'secondary')
    && !drawsLinesOverHorizontalBars(chart)) return 'unsupported';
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
  if (groups.length === 2 && kinds.has('bar') && kinds.has('area')
    && groups.some(group => group.kind === 'area' && onPrimaryCategories(group))) {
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
      && usesVisibleSecondaryCategories(chart, lineGroups[0]);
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
  // group stacks by itself, and the groups of one family are painted in file
  // order. Outside the rule:
  // - horizontal bars, which draw only the one line group of `bar-combo`;
  // - a stacked area group on a visible secondary category axis, or columns there
  //   without columns on the primary one (`usesVisibleSecondaryCategories`).
  if ([...kinds].every(kind => kind === 'bar' || kind === 'area' || kind === 'line')) {
    if (horizontalBars || !groups.every(group => onPrimaryCategories(group)
        || usesVisibleSecondaryCategories(chart, group))) return 'unsupported';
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
