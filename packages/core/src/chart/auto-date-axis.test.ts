// Automatic category axes over dates, as in the Word, PowerPoint and Excel
// control exports of auto-date-r1.
import { describe, expect, it } from 'vitest';
import type { ChartModel, ChartSeries } from '../types/chart';
import { classicPlotDispatch } from './plot-groups.js';
import { chartDateAxisPlan } from './shared/axis.js';
import { applyPlotVisibleOnly } from './source-visibility.js';

const DATES = ['45300', '45303', '45304', '45309'];
const chart = (extra: object = {}, first: object = {}, more: object[] = []): ChartModel => ({
  chartType: 'clusteredBar', title: null, categories: DATES, showDataLabels: false, showLegend: false,
  subtotalIndices: [], catAxisAutoType: true,
  series: [{ values: [5, 9, 3, 6], catFormatCode: 'yyyy\\-mm\\-dd', ...first }, ...more] as unknown as ChartSeries[],
  ...extra,
} as unknown as ChartModel);
const dated = (...args: Parameters<typeof chart>): boolean => applyPlotVisibleOnly(chart(...args)).catAxisIsDate === true;

describe('an automatic category axis', () => {
  it.each(['yyyy\\-mm\\-dd', 'm/d/yyyy', 'mmm\\-yy', 'yyyy', 'd\\-mmm', 'mmm', 'dddd', 'd', 'm', 'mm\\-dd', 'aaa',
    'yyyy"年"m"月"d"日"', '[$-409]d\\-mmm\\-yy;@', 'm/d/yyyy\\ h:mm'])('is a date axis over %s', catFormatCode => {
    expect(dated({}, { catFormatCode })).toBe(true);
  });

  it.each(['General', '0', '@', '0"d"', 'h:mm', 'mm:ss', '[h]:mm:ss'])('stays a category axis over %s', catFormatCode => {
    expect(dated({}, { catFormatCode })).toBe(false);
  });

  it('goes by the format of every cell of the first series', () => {
    const date = 'yyyy\\-mm\\-dd';
    expect(dated({}, { catFormatCode: 'General', catFormatCodes: [date, date, date, date] })).toBe(true);
    expect(dated({}, { catFormatCodes: [null, null, 'General', null] })).toBe(false);
    expect(dated({ categories: ['2024-01-09', '2024-01-12', 'total', '2024-01-18'] })).toBe(false);
    expect(dated({}, {}, [{ values: [1, 2, 3, 4], categories: ['a', 'b', 'c', 'd'] }])).toBe(true);
    expect(dated({}, { catFormatCode: undefined }, [{ values: [1, 2, 3, 4], catFormatCode: date }])).toBe(false);
  });

  it('leaves a point without a date out', () => {
    const model = applyPlotVisibleOnly(chart({ categories: ['45300', '45303', '', '45309'] }));
    expect(model.categories).toEqual(['45300', '45303', '45309']);
    expect(model.series[0].values).toEqual([5, 9, 6]);
  });

  // Word, PowerPoint and Excel exports of date-skip-r1.
  it.each([
    ['every month', 105, 7, 1, '2024-02-09'],
    ['every second month', 105, 7, 2, '2024-03-09'],
    ['every seventh month', 105, 7, 7, '2024-08-09'],
    ['every month', 21, 7, 1, '2024-02-09'],
    ['every day', 28, 1, 1, '2024-01-10'],
  ])('labels %s of %s dates %s days apart at a label skip of %s', (_name, count, step, skip, second) => {
    const categories = Array.from({ length: count }, (_, index) => String(45300 + index * step));
    const model = applyPlotVisibleOnly(chart({ categories, catAxisTickLabelSkip: skip }));
    const plan = chartDateAxisPlan(model, model.categories, false, 0.035)!;
    expect(new Date(Date.UTC(1899, 11, 30 + plan.labelTicks[1].serial)).toISOString().slice(0, 10)).toBe(second);
  });

  it('ignores a label skip with more ticks than an axis can have', () => {
    const categories = Array.from({ length: 700 }, (_, month) => String(Math.round(45300 + month * 30.5)));
    const model = applyPlotVisibleOnly(chart({ categories, catAxisTickLabelSkip: 1 }));
    expect(chartDateAxisPlan(model, model.categories, false, 0.05)!.labelTicks.length).toBeGreaterThan(10);
  });

  it('writes the ticks of a source in General like its first date', () => {
    const points = { catFormatCode: 'General', catFormatCodes: ['m/d/yy', 'yyyy', 'yyyy', 'yyyy'] };
    const linked = { catAxisFormatCode: 'General', catAxisNumberFormat: { sourceLinked: true } };
    expect(applyPlotVisibleOnly(chart(linked, points)).catAxisFormatCode).toBe('m/d/yy');
    const own = { catAxisFormatCode: '0', catAxisNumberFormat: { sourceLinked: false } };
    expect(applyPlotVisibleOnly(chart(own, points)).catAxisFormatCode).toBe('0');
  });

  it('stays a category axis where it is not automatic, or has several levels', () => {
    expect(dated({ catAxisAutoType: undefined })).toBe(false);
    expect(dated({ categoryLevels: [DATES, ['A', '', 'B', '']] })).toBe(false);
  });

  it.each(['radar', 'pie', 'surface'])('stays a category axis in a %s chart', chartType => {
    expect(dated({ chartType })).toBe(false);
  });

  describe('beside a second category axis', () => {
    const group = (kind: string, axis: string, seriesStart: number) => ({
      kind, categoryAxis: axis, valueAxis: axis, seriesStart, seriesCount: 1, grouping: kind === 'bar' ? 'clustered' : 'standard',
      barDirection: kind === 'bar' ? 'col' : null,
    });
    const combo = (secondaryCatAxis: object, line: object = {}): ChartModel => chart({
      plotGroups: [group('bar', 'primary', 0), group('line', 'secondary', 1)],
      secondaryValAxis: { hidden: false }, secondaryCatAxis: { pairedBesidePrimary: true, ...secondaryCatAxis },
    }, {}, [{ values: [3, 1, 4, 2], seriesType: 'line', useSecondaryAxis: true, ...line }]);

    it('shares its dates with a line whose axis is deleted', () => {
      const model = applyPlotVisibleOnly(combo({ hidden: true }));
      expect(model.catAxisIsDate).toBe(true);
      expect(classicPlotDispatch(model)).toBe(classicPlotDispatch(combo({ hidden: true })));
      expect(classicPlotDispatch(model)).not.toBe('unsupported');
    });

    it('takes no account of other dates on the deleted axis, and stays a category axis beside one that is drawn', () => {
      const other = { categories: ['45302', '45305', '45312', '45313'] };
      expect(applyPlotVisibleOnly(combo({ hidden: true }, other)).catAxisIsDate).toBe(true);
      expect(applyPlotVisibleOnly(combo({ hidden: false }, other)).catAxisIsDate).toBeUndefined();
    });
  });
});
