import { describe, expect, it } from 'vitest';
import type { ChartModel, ChartSeries, SecondaryValueAxis } from '../types/chart';
import { renderChart } from './renderer.js';
import { renderSimpleThreeDChart } from './three-d-renderer.js';
import { categoryLabelDepth, categoryLabelReachPx, wrapMeasuredText } from './shared/axis.js';
import { drawSecondaryCategoryAxis, secondaryCategoryLabelExtraH, secondaryCategoryScale } from './shared/secondary-axis.js';
import { categoryNameLabel, categoryTickLabeler, secondaryCategoryTickLabeler } from './category-tick-label.js';

const RECT = { x: 0, y: 0, w: 900, h: 400 };

function recorder(texts: string[]): CanvasRenderingContext2D {
  const state: Record<string, unknown> = { font: '10px sans-serif' };
  return new Proxy(state, {
    get(_target, prop: string) {
      if (prop in state) return state[prop];
      switch (prop) {
        case 'measureText': return (text: string) => ({ width: text.length * 5 });
        case 'fillText': return (text: string) => { texts.push(text); };
        case 'getLineDash': return () => [];
        case 'createLinearGradient':
        case 'createRadialGradient': return () => ({ addColorStop() {} });
        default: return () => undefined;
      }
    },
  }) as unknown as CanvasRenderingContext2D;
}

function paintedTexts(chart: ChartModel, threeD = false): string[] {
  const texts: string[] = [];
  const ctx = recorder(texts);
  if (threeD) renderSimpleThreeDChart(ctx, chart, RECT, 1);
  else renderChart(ctx, chart, RECT, 1);
  return texts;
}

const LINKED = { authoredCode: 'General', sourceLinked: true };
/** As the parsers give them: an own list that repeats the chart's. */
const CATEGORIES = ['45000', '45001', '0.5', '7'];
const CODES = [null, 'yyyy\\-mm\\-dd', '0%', 'General'];
const OWN_LABELS = ['first 2023', '2023-03-16', '50%', '7'];

function chart(over: Partial<ChartModel> = {}, own: Partial<ChartSeries> = {}): ChartModel {
  return {
    chartType: 'clusteredBar', title: null, categories: CATEGORIES,
    series: [{ name: 'S', color: null, values: [1, 2, 3, 4], catFormatCode: '"first "yyyy', catFormatCodes: CODES, ...own }],
    catAxisFormatCode: '"first "yyyy', catAxisNumberFormat: LINKED,
    catAxisCrossBetween: 'between', valAxisMajorTickMark: 'none', catAxisMajorTickMark: 'none',
    showDataLabels: false, showLegend: false, subtotalIndices: [],
    ...over,
  } as ChartModel;
}

describe('category labels of an axis linked to its source', () => {
  it.each(['clusteredBar', 'clusteredBarH', 'line', 'area', 'radar', 'stock'])(
    'take the formats of their own points in a %s chart', (chartType) => {
      const over = chartType === 'stock'
        ? { chartType, series: ['High', 'Low', 'Close'].map((name, index) => ({
          ...chart().series[0], name, values: [9, 8, 7, 6].map(value => value - index),
        })) }
        : { chartType };
      expect(paintedTexts(chart(over))).toEqual(expect.arrayContaining(OWN_LABELS));
    });

  it('take them in a 3-D chart', () => {
    const threeD = { view3dPresent: true, rotationX: 15, rotationY: 20, barGrouping: 'clustered' };
    const painted = paintedTexts(chart({ threeD } as Partial<ChartModel>), true);
    expect(painted).toEqual(expect.arrayContaining(OWN_LABELS));
  });

  it('take them in the header of a data table', () => {
    const dataTable = { showKeys: false, showHorizontalBorder: true, showVerticalBorder: true, showOutline: true };
    const painted = paintedTexts(chart({ dataTable } as Partial<ChartModel>));
    expect(painted).toEqual(expect.arrayContaining(OWN_LABELS));
  });

  it('leave the header of a data table alone where the axis is not linked', () => {
    const dataTable = { showKeys: false, showHorizontalBorder: true, showVerticalBorder: true, showOutline: true };
    const painted = paintedTexts(chart({
      dataTable, catAxisFormatCode: '0.0', catAxisNumberFormat: { authoredCode: '0.0', sourceLinked: false },
    } as Partial<ChartModel>, { catFormatCode: null }));
    expect(painted).toEqual(expect.arrayContaining(['45000.0', '45001.0', '0.5', '7.0']));
  });

  it('take them on a secondary axis and in the measured label room', () => {
    const model = chart();
    const axis = { formatCode: '"first "yyyy', numberFormat: LINKED, hidden: false, lineHidden: true } as unknown as SecondaryValueAxis;
    const texts: string[] = [];
    const ctx = recorder(texts);
    drawSecondaryCategoryAxis(ctx, model, axis, model.categories, RECT, 0, 900, 1, {
      scale: secondaryCategoryScale(4, axis, axis, model), axisY: 20, ticksAbove: true, labelY: 20,
      labelSide: 'top', labelTickClearance: 0, titleAnchorY: 0, titleAbove: true,
    }, true);
    expect(texts).toEqual(OWN_LABELS);
    const twoLines = { ...model, series: [{ ...model.series[0], catFormatCodes: ['"a\nb"0', null, null, null] }] };
    expect(secondaryCategoryLabelExtraH(model.categories, axis, twoLines, 10, true)).toBeGreaterThan(0);

    const wide = (codes: string[]) => ({ ...model, catAxisCrossBetween: 'midCat',
      series: [{ ...model.series[0], catFormatCodes: codes }] }) as ChartModel;
    const long = '"a very long label indeed "0';
    const room = (codes: string[], turned: boolean) => turned
      ? categoryLabelDepth(ctx, { ...wide(codes), catAxisLabelRotation: -5400000 } as ChartModel, CATEGORIES, true, 10, 12, 900, 900, () => null).depth
      : categoryLabelReachPx(ctx, { ...wide(codes), catAxisLabelRotation: 0 } as ChartModel, CATEGORIES, true, 10, 900)[0];
    for (const turned of [false, true]) {
      expect(room([long, '0', '0', '0'], turned)).toBeGreaterThan(room(['0', '0', '0', '0'], turned));
    }
  });

  it('draws the control case of a first cell without a record', () => {
    const next = '"next "yyyy\\-mm\\-dd';
    const painted = paintedTexts(chart(
      { categories: ['', '45001', '45002'], catAxisFormatCode: null },
      { values: [1, 2, 3], categories: ['', '45001', '45002'], catFormatCode: null, catFormatCodes: [null, next, next] },
    ));
    expect(painted).toEqual(expect.arrayContaining(['next 2023-03-16', 'next 2023-03-17']));
    expect(painted).not.toContain('45001');
  });
});

const labels = (model: ChartModel, categories = model.categories): string[] => {
  const labelAt = categoryTickLabeler(model, categories, true);
  return categories.map((_, index) => labelAt(index).text);
};

// The control category-formats, rendered by Word, PowerPoint and Excel.
describe('category labels as in the control category-formats', () => {
  const DATES = ['45292', '45293', '45294', '45295'];
  const DATE_CODES = [null, '"own "yyyy', '"own "yyyy', 'm/d/yyyy'];
  const dates = (over: Partial<ChartModel> = {}) =>
    chart({ categories: DATES, ...over }, { categories: [...DATES], catFormatCodes: DATE_CODES });
  const dataTable = { showKeys: false, showHorizontalBorder: true, showVerticalBorder: true, showOutline: true };
  const threeD = { view3dPresent: true, rotationX: 15, rotationY: 20, barGrouping: 'clustered' };
  const count = (texts: string[], text: string) => texts.filter(painted => painted === text).length;

  it.each([
    ['date axis (c16, c18)', { catAxisIsDate: true }],
    ['axis of automatic type with dates only (c25)', { catAxisAutoType: true }],
  ])('have the format of the source on a %s', (_name, axis) => {
    for (const [over, is3D] of [
      [{}, false], [{ chartType: 'line' }, false], [{ threeD }, true],
    ] as const) {
      const painted = paintedTexts(dates({ ...axis, ...over } as Partial<ChartModel>), is3D);
      expect(painted).toContain('first 2024');
      expect(painted.filter(text => /own|1\/4/.test(text))).toEqual([]);
    }
    const secondary = { formatCode: '"two "yyyy', numberFormat: LINKED,
      dateAxis: 'catAxisIsDate' in axis, autoType: 'catAxisAutoType' in axis } as unknown as SecondaryValueAxis;
    const model = dates();
    const labelAt = secondaryCategoryTickLabeler(model, secondary, model.categories, true);
    expect(DATES.map((_, index) => labelAt(index).text)).toEqual(Array(4).fill('two 2024'));
  });

  it('have their own formats on an axis of automatic type with other numbers', () => {
    expect(paintedTexts(chart({ catAxisAutoType: true }))).toEqual(expect.arrayContaining(OWN_LABELS));
    const times = chart({ catAxisAutoType: true, categories: ['0.25', '0.5'] },
      { categories: ['0.25', '0.5'], catFormatCode: 'h:mm', catFormatCodes: [null, '"at "h:mm'] });
    expect(labels(times)[1]).toBe('at 12:00');
  });

  it('skip a blank category when they are all dates', () => {
    const categories = ['', ...DATES.slice(1)];
    const model = chart({ catAxisAutoType: true, categories }, { categories, catFormatCodes: DATE_CODES });
    expect(labels(model)).toEqual(['', 'first 2024', 'first 2024', 'first 2024']);
  });

  it.each([{ catAxisIsDate: true }, { catAxisAutoType: true }])('of points stay dates where the source is General (%o)', (axis) => {
    const codes = ['yyyy', '"own "yyyy', '"own "yyyy', '"own "yyyy'];
    const model = chart({ ...axis, categories: DATES, catAxisFormatCode: null },
      { categories: [...DATES], catFormatCode: null, catFormatCodes: codes });
    expect(labels(model)).toEqual(['2024', 'own 2024', 'own 2024', 'own 2024']);
  });

  it('name a point by the axis and the list that it uses, in the date system of the chart', () => {
    const model = chart({ date1904: true, secondaryCatAxis: { numberFormat: { authoredCode: 'x', sourceLinked: false } } } as Partial<ChartModel>);
    const [series] = model.series;
    const name = (own: Partial<ChartSeries>, list = CATEGORIES) => categoryNameLabel(model, { ...series, ...own }, list, 0, true).text;
    expect(name({})).toBe('first 2027');
    expect(name({ useSecondaryAxis: true })).toBe('45000');
    // Another list than its own: the format of the series that supplies the text, as on the axis.
    expect(name({ categories: ['1'] })).toBe('first 2027');
    expect(name({ categories: ['1'] }, ['45001'])).toBe('45001');
  });

  it('have the axis format in a data table under an axis that is not linked (c15)', () => {
    const painted = paintedTexts(chart({
      dataTable, catAxisFormatCode: '"axis "yyyy', catAxisNumberFormat: { authoredCode: '"axis "yyyy', sourceLinked: false },
    } as Partial<ChartModel>));
    expect(count(painted, 'axis 2023')).toBe(2);
    expect(painted).not.toContain('first 2023');
  });

  // The control table-header-format, alike in Word, PowerPoint and Excel.
  const UNLINKED = { catAxisFormatCode: '"axis "yyyy', catAxisNumberFormat: { authoredCode: '"axis "yyyy', sourceLinked: false } };
  const HEADER = ['first 2024', 'own 2024', 'own 2024', '1/4/2024'];
  const header = (over: object, own: Partial<ChartSeries> = {}) => paintedTexts(chart(
    { dataTable, categories: DATES, ...over } as Partial<ChartModel>, { categories: [...DATES], catFormatCodes: DATE_CODES, ...own }));

  it.each([
    ['date axis, linked (t10)', { catAxisIsDate: true }],
    ['date axis, not linked (t09)', { catAxisIsDate: true, ...UNLINKED }],
    ['axis of automatic type, linked (t12)', { catAxisAutoType: true }],
    ['axis of automatic type, not linked (t11)', { catAxisAutoType: true, ...UNLINKED }],
  ])('have the format of each point in a data table under a %s', (_name, over) => {
    const painted = header(over);
    for (const text of HEADER) expect(painted).toContain(text);
    expect(count(painted, 'own 2024')).toBe(2);
  });

  it('have one source format in a data table under dates that are not linked (t01, t03)', () => {
    for (const axis of [{ catAxisIsDate: true }, { catAxisAutoType: true }]) {
      expect(count(header({ ...axis, ...UNLINKED }, { catFormatCodes: undefined }), 'first 2024')).toBe(4);
    }
  });

  it('have the axis format in a data table over a source in General (t13, t14)', () => {
    for (const axis of [{ catAxisIsDate: true }, { catAxisAutoType: true }]) {
      const painted = header({ ...axis, ...UNLINKED }, { catFormatCode: 'General', catFormatCodes: undefined });
      expect(count(painted, 'axis 2024')).toBeGreaterThanOrEqual(4);
      expect(painted).not.toContain('45292');
    }
  });

  it.each(['clusteredBar', 'line', 'area', 'radar', '3-D'])(
    'have the point formats as category names in the data labels of a %s chart (c20)', (type) => {
      const model = (over: Partial<ChartModel> = {}) => paintedTexts(chart({
        chartType: type === '3-D' ? 'clusteredBar' : type, ...(type === '3-D' ? { threeD } : {}), ...over,
      } as Partial<ChartModel>, {
        seriesDataLabels: { showCatName: true, showVal: false, showSerName: false, showPercent: false },
      } as Partial<ChartSeries>), type === '3-D');
      for (const label of OWN_LABELS) expect(count(model(), label)).toBe(2);
      // Not observed for an axis with its own format: the cached text stays.
      const unlinked = model({ catAxisNumberFormat: { authoredCode: 'x', sourceLinked: false } });
      expect(count(unlinked, '45000')).toBe(1);
    });
});

describe('categoryTickLabeler', () => {
  it('keeps the axis code on an axis that is not linked', () => {
    const axisCode = ['first 2023', 'first 2023', 'first 1899', 'first 1900'];
    expect(labels(chart({ catAxisNumberFormat: { authoredCode: 'x', sourceLinked: false } }))).toEqual(axisCode);
    expect(labels(chart({ catAxisNumberFormat: null }))).toEqual(axisCode);
    // Omitted, sourceLinked is true.
    expect(labels(chart({ catAxisNumberFormat: { authoredCode: 'x' } }))).toEqual(OWN_LABELS);
  });

  it('gives a point left out of the list the format of the source, not of the axis', () => {
    const own = { catFormatCodes: [null, null, '0%', null] };
    expect(labels(chart({ catAxisFormatCode: 'yyyy' }, { ...own, catFormatCode: null }))).toEqual(['45000', '45001', '50%', '7']);
    expect(labels(chart({ catAxisFormatCode: 'yyyy' }, { ...own, catFormatCode: '0.0' }))).toEqual(['45000.0', '45001.0', '50%', '7.0']);
    expect(labels(chart({ catAxisFormatCode: '0.0' }, { catFormatCodes: null }))).toEqual(['45000.0', '45001.0', '0.5', '7.0']);
  });

  it('takes the formats of the series whose labels are painted', () => {
    const other: ChartSeries = { name: 'T', color: null, values: [1], categories: ['1'], catFormatCode: null, catFormatCodes: ['0.00'] };
    const model = chart();
    model.series = [other, { ...model.series[0], categories: [...CATEGORIES] }];
    expect(labels(model)).toEqual(OWN_LABELS);
    expect(labels(model, other.categories!)).toEqual(['1.00']);
    const labelAt = secondaryCategoryTickLabeler(
      model, { formatCode: null, numberFormat: LINKED } as never, other.categories!, true,
    );
    expect(labelAt(0).text).toBe('1.00');
    // A secondary axis without c:numFmt does not take the primary axis's link.
    const unlinked = secondaryCategoryTickLabeler(model, { formatCode: null } as never, other.categories!, true);
    expect(unlinked(0).text).toBe('1');
  });
});

describe('a long label without spaces', () => {
  it('is measured in proportion to its length', () => {
    const measured = (length: number): number => {
      let characters = 0;
      const text = Array.from({ length }, (_, index) => 'iMn'[index % 3]).join('');
      const width = (part: string): number => [...part].reduce((sum, char) => sum + (char === 'M' ? 9 : char === 'i' ? 3 : 6), 0);
      const lines = wrapMeasuredText({
        measureText: (part: string) => { characters += part.length; return { width: width(part) }; },
      } as unknown as CanvasRenderingContext2D, text, 60);
      expect(lines.join('')).toBe(text);
      // Each line takes all that has room.
      lines.slice(0, -1).forEach((line, index) => {
        expect(width(line)).toBeLessThanOrEqual(60);
        expect(width(line + lines[index + 1][0])).toBeGreaterThan(60);
      });
      return characters;
    };
    expect(measured(8000) / measured(1000)).toBeLessThan(9);
  });
});
