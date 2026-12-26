import { expect, test } from 'vitest';
import type { ChartModel, ChartPlotGroup } from '../types/chart.js';
import { classicPlotDispatch, legendFollowsFamilyOrder } from './plot-groups.js';

type Kind = 'bar' | 'line' | 'area';

// Excel's secondary-axis combo: the first group on the primary axes, the
// second on the secondary value axis and its deleted category axis.
function combo(
  kinds: [Kind, Kind],
  secondaryCatAxis: { hidden: boolean; orientation?: string; dateAxis?: boolean; pairedBesidePrimary?: boolean },
): ChartModel {
  const group = (kind: Kind, start: number, axis: 'primary' | 'secondary'): ChartPlotGroup => ({
    kind, seriesStart: start, seriesCount: 1, grouping: kind === 'bar' ? 'clustered' : 'standard',
    ...(kind === 'bar' ? { barDirection: 'col' } : {}),
    categoryAxis: axis, valueAxis: axis, seriesAxis: 'none',
  } as ChartPlotGroup);
  return {
    chartType: kinds[0] === 'bar' ? 'clusteredBar' : kinds[0],
    categories: ['a', 'b', 'c'],
    series: [{ values: [1, 2, 3] }, { values: [4, 5, 6] }],
    secondaryCatAxis,
    secondaryValAxis: { hidden: false },
    plotGroups: [group(kinds[0], 0, 'primary'), group(kinds[1], 1, 'secondary')],
  } as unknown as ChartModel;
}

test('groups on a deleted secondary category axis share the primary categories', () => {
  const hidden = { hidden: true };
  expect(classicPlotDispatch(combo(['bar', 'line'], hidden))).toBe('bar-combo');
  expect(classicPlotDispatch(combo(['line', 'bar'], hidden))).toBe('bar-combo');
  expect(classicPlotDispatch(combo(['bar', 'area'], hidden))).toBe('bar-combo');
  expect(classicPlotDispatch(combo(['line', 'line'], hidden))).toBe('line-groups');
  expect(classicPlotDispatch(combo(['area', 'line'], hidden))).toBe('area-groups');
});

test('a line on the shared category axis and a secondary value axis is a bar combo (#2616)', () => {
  // Three axes: both groups name the one category axis; the line names the
  // secondary value axis. There is no secondary category axis at all.
  const model = combo(['bar', 'line'], { hidden: true });
  const [bar, line] = model.plotGroups!;
  const shared = {
    ...model,
    secondaryCatAxis: undefined,
    plotGroups: [bar, { ...line, categoryAxis: 'primary' as const }],
  };
  expect(classicPlotDispatch(shared)).toBe('bar-combo');
  expect(classicPlotDispatch({
    ...shared, plotGroups: [{ ...line, categoryAxis: 'primary' as const }, bar]
      .map((group, index) => ({ ...group, seriesStart: index })),
  })).toBe('bar-combo');
  // Same-side value axes the parser could not tell apart stay unsupported.
  expect(classicPlotDispatch({
    ...shared,
    plotGroups: [bar, { ...line, categoryAxis: 'primary' as const, valueAxis: 'unresolved' as const }],
  })).toBe('unsupported');
});

test('only a line on both visible secondary axes pairs with columns on primary categories', () => {
  const model = combo(['bar', 'line'], { hidden: false });
  const [bar, line] = model.plotGroups!;
  expect(classicPlotDispatch(model)).toBe('bar-combo');
  expect(classicPlotDispatch({
    ...model, secondaryCatAxis: { ...model.secondaryCatAxis!, dateAxis: true },
  })).toBe('unsupported');
  expect(classicPlotDispatch({
    ...model, secondaryCatAxis: { ...model.secondaryCatAxis!, orientation: 'maxMin' },
    secondaryValAxis: { ...model.secondaryValAxis!, crosses: 'max', crossBetween: 'midCat' },
  })).toBe('unsupported');
  expect(classicPlotDispatch({
    ...model, chartType: 'clusteredBarH', plotGroups: [{ ...bar, barDirection: 'bar' }, line],
  })).toBe('unsupported');
  expect(classicPlotDispatch({
    ...model, plotGroups: [{ ...bar, categoryAxis: 'secondary', valueAxis: 'secondary' }, line],
  })).toBe('unsupported');
  expect(classicPlotDispatch({
    ...model, plotGroups: [bar, { ...line, valueAxis: 'primary' }],
  })).toBe('unsupported');
});

test('a visible or reversed secondary category axis stays outside the shared painters', () => {
  // A visible axis has its own label row; a reversed deleted one reverses its
  // series (Excel), which one shared category scale cannot draw.
  expect(classicPlotDispatch(combo(['line', 'line'], { hidden: false }))).toBe('unsupported');
  const reversed = { hidden: true, orientation: 'maxMin' };
  expect(classicPlotDispatch(combo(['bar', 'line'], reversed))).toBe('unsupported');
  expect(classicPlotDispatch(combo(['area', 'line'], reversed))).toBe('unsupported');
  // Both reversed: a crosses="max" secondary value axis would sit on the left.
  expect(classicPlotDispatch({ ...combo(['line', 'line'], reversed), catAxisOrientation: 'maxMin' }))
    .toBe('unsupported');
});

test('a group on a deleted secondary category axis shares the dates of the first axis', () => {
  // The first axis decides, whatever type the deleted one has.
  for (const dateAxis of [true, false]) {
    const dated = { ...combo(['line', 'line'], { hidden: true, dateAxis }), catAxisIsDate: true };
    expect(classicPlotDispatch(dated)).toBe('line-groups');
    expect(classicPlotDispatch({ ...dated, catAxisIsDate: false })).toBe('line-groups');
  }
  // Bounds of its own put the points on another scale.
  const bounded = (first: object, second: object) => classicPlotDispatch({
    ...combo(['bar', 'line'], { hidden: true, dateAxis: true, ...second }), catAxisIsDate: true, ...first,
  } as ChartModel);
  expect(bounded({}, { min: 45283 })).toBe('unsupported');
  expect(bounded({}, { max: 45330 })).toBe('unsupported');
  expect(bounded({ catAxisMin: 45283 }, { min: 45283 })).toBe('bar-combo');
  expect(bounded({ catAxisMin: 45283 }, {})).toBe('bar-combo');
  // Shown, a second date axis has dates of its own, which no painter has yet.
  const shown = { ...combo(['bar', 'line'], { hidden: false, dateAxis: true }), catAxisIsDate: true };
  expect(classicPlotDispatch(shown)).toBe('unsupported');
});

test('columns beside a date axis and a category axis keep their route', () => {
  // The kinds tell these axes apart, so the parser reports no pairing by ids.
  const bars = (kinds: [Kind, Kind], first: object, second: object, points = [4, 5, 6]): string => {
    const model = combo(kinds, { hidden: true, ...second });
    return classicPlotDispatch({ ...model, ...first, series: [model.series[0],
      { ...model.series[1], values: points, categories: points.map(String) }] } as ChartModel);
  };
  const fewer = [4, 5];
  const date = { catAxisIsDate: true };
  expect(bars(['bar', 'bar'], date, {}, fewer)).toBe('bar-combo');
  expect(bars(['bar', 'bar'], {}, { dateAxis: true }, fewer)).toBe('bar-combo');
  expect(bars(['bar', 'bar'], { ...date, catAxisOrientation: 'maxMin' }, {})).toBe('bar-combo');
  for (const kinds of [['bar', 'bar'], ['area', 'bar']] as [Kind, Kind][]) {
    expect(bars(kinds, date, { hidden: false })).toBe('bar-combo');
    expect(bars(kinds, {}, { hidden: false, dateAxis: true })).toBe('bar-combo');
  }
  // Two date axes were not told apart before.
  expect(bars(['bar', 'bar'], date, { dateAxis: true, pairedBesidePrimary: true }, fewer)).toBe('unsupported');
});

test('a line on deleted secondary categories shares the plot of horizontal bars', () => {
  const horizontal = (extra: object = {}, axis: object = {}): ChartModel => {
    const model = combo(['bar', 'line'], { hidden: true });
    (model.plotGroups as ChartPlotGroup[])[0].barDirection = 'bar';
    return { ...model, secondaryValAxis: { ...model.secondaryValAxis, crosses: 'max', ...axis }, ...extra } as ChartModel;
  };
  expect(classicPlotDispatch(horizontal())).toBe('bar-combo');
  // What no control shows keeps the placeholder, so that no line is dropped.
  for (const chart of [
    horizontal({}, { crosses: 'autoZero' }), horizontal({}, { orientation: 'maxMin' }),
    horizontal({}, { crossBetween: 'midCat' }), horizontal({ catAxisCrossBetween: 'midCat' }),
    horizontal({ valAxisOrientation: 'maxMin' }), horizontal({ catAxisOrientation: 'maxMin' }),
    horizontal({ catAxisIsDate: true }), horizontal({ secondaryCatAxis: { hidden: false } }),
  ]) expect(classicPlotDispatch(chart)).toBe('unsupported');
});

test('horizontal bars take bars on a second value axis, and no other group there', () => {
  // A line or an area on the second value axis of their categories would be
  // missing. openpyxl writes the shared category axis.
  const horizontal = (kinds: [Kind, Kind], groupAxis: object, axis: object = {}): ChartModel => {
    const model = combo(kinds, { hidden: true });
    const groups = (model.plotGroups as ChartPlotGroup[]).map(group => ({
      ...group, ...(group.kind === 'bar' ? { barDirection: 'bar' } : {}),
    }) as ChartPlotGroup);
    groups[1] = { ...groups[1], ...groupAxis };
    return {
      ...model, chartType: 'clusteredBarH', plotGroups: groups,
      secondaryValAxis: { ...model.secondaryValAxis, crosses: 'max', ...axis },
    } as ChartModel;
  };
  const shared = { categoryAxis: 'primary', valueAxis: 'secondary' };
  const paired = { categoryAxis: 'secondary', valueAxis: 'secondary' };
  const percent = horizontal(['bar', 'bar'], { ...paired, grouping: 'percentStacked' });
  for (const chart of [
    horizontal(['bar', 'bar'], shared), horizontal(['bar', 'bar'], shared, { hidden: true }),
    horizontal(['bar', 'bar'], paired), percent,
  ]) expect(classicPlotDispatch(chart)).toBe('bar-pair');
  for (const chart of [
    horizontal(['bar', 'line'], shared), horizontal(['bar', 'area'], shared),
    { ...horizontal(['bar', 'bar'], paired), catAxisIsDate: true },
    horizontal(['bar', 'bar'], { ...paired, barDirection: 'col' }),
    { ...percent, valAxisHidden: true },
  ]) expect(classicPlotDispatch(chart)).toBe('unsupported');
  expect(classicPlotDispatch(horizontal(['bar', 'bar'], { categoryAxis: 'primary', valueAxis: 'primary' })))
    .toBe('bar-combo');
});

test('bar routes keep a deleted secondary category axis they drew before sharing', () => {
  // A bar-only scene and the bar group of a bar + area pair reached their
  // routes whatever their category axis; a placeholder there would lose a
  // chart that drew.
  const variants: ChartModel[] = [
    { ...combo(['bar', 'bar'], { hidden: true, orientation: 'maxMin' }), catAxisOrientation: 'maxMin' },
    combo(['bar', 'bar'], { hidden: true, dateAxis: true }),
    { ...combo(['bar', 'bar'], { hidden: true }), catAxisIsDate: true },
    { ...combo(['area', 'bar'], { hidden: true }), catAxisIsDate: true },
  ];
  const midCat = combo(['bar', 'bar'], { hidden: true });
  (midCat.secondaryValAxis as { crossBetween?: string }).crossBetween = 'midCat';
  const areaMidCat = combo(['area', 'bar'], { hidden: true });
  (areaMidCat.secondaryValAxis as { crossBetween?: string }).crossBetween = 'midCat';
  const longer = combo(['bar', 'bar'], { hidden: true });
  longer.series[1] = { ...longer.series[1], categories: ['a', 'b', 'c', 'd'], values: [1, 2, 3, 4] };
  for (const model of [...variants, midCat, areaMidCat, longer]) {
    expect(classicPlotDispatch(model)).toBe('bar-combo');
  }
  // Resolved by position, a reversed deleted axis kept the bar route too.
  expect(classicPlotDispatch(combo(['bar', 'bar'], { hidden: true, orientation: 'maxMin' })))
    .toBe('bar-combo');
  expect(classicPlotDispatch(combo(['area', 'bar'], { hidden: true, orientation: 'maxMin' })))
    .toBe('bar-combo');
});

test('an axis paired beside the primary one draws only when it shares', () => {
  // Sharing opened that form to every route; one that cannot share stays out.
  const beside = { hidden: true, pairedBesidePrimary: true };
  expect(classicPlotDispatch(combo(['bar', 'bar'], beside))).toBe('bar-combo');
  expect(classicPlotDispatch(combo(['area', 'bar'], beside))).toBe('bar-combo');
  expect(classicPlotDispatch(combo(['bar', 'bar'], { ...beside, orientation: 'maxMin' })))
    .toBe('unsupported');
  expect(classicPlotDispatch({
    ...combo(['bar', 'bar'], { ...beside, orientation: 'maxMin' }), catAxisOrientation: 'maxMin',
  })).toBe('unsupported');
});

test('a visible axis beside the primary one draws groups with a category scale of their own', () => {
  const beside = { hidden: false, pairedBesidePrimary: true };
  expect(classicPlotDispatch(combo(['bar', 'line'], beside))).toBe('bar-combo');
  expect(classicPlotDispatch(combo(['bar', 'area'], beside))).toBe('mixed-bar');
  expect(classicPlotDispatch(combo(['bar', 'bar'], beside))).toBe('bar-combo');
  const dated = { ...combo(['bar', 'bar'], beside), catAxisIsDate: true };
  const horizontal = combo(['bar', 'bar'], beside);
  (horizontal.plotGroups as ChartPlotGroup[])[0].barDirection = 'bar';
  const reversed = { ...combo(['bar', 'bar'], beside), catAxisOrientation: 'maxMin' } as ChartModel;
  for (const chart of [dated, horizontal, reversed, combo(['bar', 'bar'], { ...beside, orientation: 'maxMin' }), combo(['bar', 'bar'], { ...beside, dateAxis: true })]) {
    expect(classicPlotDispatch(chart)).toBe('unsupported');
  }
  for (const kinds of [['line', 'bar'], ['area', 'bar'], ['line', 'line'], ['area', 'area']] as [Kind, Kind][]) {
    expect(classicPlotDispatch(combo(kinds, beside))).toBe('unsupported');
  }
  expect(classicPlotDispatch(combo(['bar', 'line'], { ...beside, orientation: 'maxMin' }))).toBe('unsupported');
});

test('crossBetween of the value axis across a deleted secondary category axis is ignored', () => {
  // PowerPoint control export: a midCat area over columns keeps their bands.
  for (const [kinds, route] of [
    [['line', 'line'], 'line-groups'], [['bar', 'line'], 'bar-combo'], [['bar', 'area'], 'bar-combo'],
  ] as Array<[[Kind, Kind], string]>) {
    const midCat = combo(kinds, { hidden: true, pairedBesidePrimary: true });
    (midCat.secondaryValAxis as { crossBetween?: string }).crossBetween = 'midCat';
    expect(classicPlotDispatch(midCat)).toBe(route);
    expect(classicPlotDispatch({ ...midCat, catAxisCrossBetween: 'midCat' })).toBe(route);
  }
});

test('a series without its own categories carries the chart category count', () => {
  // The parser leaves the first series' categories on the chart, so a first
  // series with fewer values than categories still shares them.
  const short = combo(['bar', 'line'], { hidden: true });
  short.series[0] = { ...short.series[0], values: [4] };
  short.series[1] = { ...short.series[1], categories: ['a', 'b', 'c'] };
  expect(classicPlotDispatch(short)).toBe('bar-combo');
  const lines = combo(['line', 'line'], { hidden: true });
  lines.series[0] = { ...lines.series[0], values: [4] };
  expect(classicPlotDispatch(lines)).toBe('line-groups');
});

test('a deleted secondary axis with its own category count stays outside', () => {
  // Its categories spread across the plot independently; the shared scale
  // would truncate or misplace them.
  const longer = combo(['line', 'line'], { hidden: true });
  longer.series[1] = { ...longer.series[1], categories: ['a', 'b', 'c', 'd', 'e'], values: [1, 2, 3, 4, 5] };
  expect(classicPlotDispatch(longer)).toBe('unsupported');
  const shorter = combo(['bar', 'line'], { hidden: true });
  shorter.series[1] = { ...shorter.series[1], categories: ['a', 'b'], values: [1, 2] };
  expect(classicPlotDispatch(shorter)).toBe('unsupported');
  // A longer primary group behind a secondary group listed first.
  const primaryLonger = combo(['line', 'line'], { hidden: true });
  primaryLonger.series[0] = { ...primaryLonger.series[0], categories: ['a', 'b', 'c', 'd', 'e'], values: [1, 2, 3, 400, 500] };
  expect(classicPlotDispatch(primaryLonger)).toBe('unsupported');
  // Blank trailing values over the same categories still share them.
  const blanks = combo(['bar', 'line'], { hidden: true });
  blanks.series[1] = { ...blanks.series[1], values: [1, null, null] };
  expect(classicPlotDispatch(blanks)).toBe('bar-combo');
});

test('area, column and line groups mix in any file order and on both value axes', () => {
  type Group = [Kind, 'primary' | 'secondary', grouping?: string];
  const mix = (groups: Group[], extra: object = {}): string => classicPlotDispatch({
    chartType: groups.some(([kind]) => kind === 'bar') ? 'clusteredBar' : 'area',
    categories: ['a', 'b', 'c'],
    series: groups.map(() => ({ values: [1, 2, 3] })),
    secondaryCatAxis: { hidden: true },
    secondaryValAxis: { hidden: false },
    plotGroups: groups.map(([kind, axis, grouping], seriesStart) => ({
      kind, seriesStart, seriesCount: 1, grouping: grouping ?? 'standard',
      ...(kind === 'bar' ? { barDirection: 'col' } : {}),
      categoryAxis: axis, valueAxis: axis, seriesAxis: 'none',
    })),
    ...extra,
  } as unknown as ChartModel);
  expect(mix([['area', 'primary'], ['bar', 'primary'], ['line', 'primary']])).toBe('mixed-bar');
  expect(mix([['line', 'primary'], ['bar', 'primary'], ['area', 'primary']])).toBe('mixed-bar');
  expect(mix([['bar', 'primary'], ['area', 'primary'], ['line', 'secondary']])).toBe('mixed-bar');
  expect(mix([['bar', 'primary'], ['line', 'primary'], ['line', 'secondary']])).toBe('mixed-bar');
  expect(mix([
    ['bar', 'primary'], ['bar', 'secondary'], ['line', 'primary'], ['line', 'secondary'],
  ])).toBe('mixed-bar');
  expect(mix([['line', 'primary'], ['area', 'primary']])).toBe('mixed-area');
  expect(mix([['area', 'primary', 'stacked'], ['line', 'primary', 'stacked']])).toBe('mixed-area');
  expect(mix([['area', 'primary'], ['line', 'secondary', 'stacked']])).toBe('mixed-area');
  // A line or an unstacked area has its own scale on a visible secondary
  // category axis, and columns beside others.
  const visible = { secondaryCatAxis: { hidden: false } };
  expect(mix([['area', 'primary'], ['line', 'secondary']], visible)).toBe('mixed-bar');
  expect(mix([['line', 'primary'], ['area', 'secondary']], visible)).toBe('mixed-bar');
  expect(mix([['bar', 'primary'], ['area', 'secondary']], visible)).toBe('mixed-bar');
  expect(mix([['bar', 'primary'], ['area', 'secondary', 'stacked']], visible)).toBe('unsupported');
  expect(mix([['line', 'primary'], ['bar', 'secondary']], visible)).toBe('unsupported');
  expect(mix([['bar', 'primary'], ['bar', 'secondary'], ['line', 'primary']], visible)).toBe('mixed-bar');
  expect(mix([['bar', 'primary'], ['bar', 'secondary', 'stacked'], ['line', 'secondary']], visible)).toBe('mixed-bar');
  expect(mix([['bar', 'primary'], ['bar', 'secondary'], ['area', 'primary']], visible)).toBe('unsupported');
  const onTicks = { catAxisCrossBetween: 'midCat' };
  expect(mix([['area', 'primary'], ['bar', 'primary'], ['line', 'primary']], onTicks)).toBe('mixed-bar');
  expect(mix([['line', 'primary'], ['area', 'primary']], onTicks)).toBe('mixed-area');
});

test('horizontal bars stay outside the area, column and line mix', () => {
  const model = combo(['bar', 'line'], { hidden: true });
  const [bar, line] = model.plotGroups!;
  expect(classicPlotDispatch({
    ...model, chartType: 'clusteredBarH',
    series: [...model.series, model.series[0]],
    plotGroups: [
      { ...bar, barDirection: 'bar' }, line,
      { ...line, kind: 'area', seriesStart: 2 },
    ],
  } as ChartModel)).toBe('unsupported');
});

test('the family order of the legend leaves other families in file order', () => {
  expect(legendFollowsFamilyOrder(combo(['line', 'bar'], { hidden: true }))).toBe(true);
  expect(legendFollowsFamilyOrder(combo(['bar', 'scatter'] as unknown as [Kind, Kind], { hidden: true }))).toBe(false);
});
