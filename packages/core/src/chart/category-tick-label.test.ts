import { describe, expect, it } from 'vitest';
import type { ChartModel, ChartSeries, SecondaryValueAxis } from '../types/chart';
import { renderChart } from './renderer.js';
import { renderSimpleThreeDChart } from './three-d-renderer.js';
import { categoryLabelDepth, categoryLabelReachPx } from './shared/axis.js';
import { drawSecondaryCategoryAxis, secondaryCategoryLabelExtraH, secondaryCategoryScale } from './shared/secondary-axis.js';
import { categoryTickLabeler, secondaryCategoryTickLabeler } from './category-tick-label.js';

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
      ? categoryLabelDepth(ctx, { ...wide(codes), catAxisLabelRotation: -5400000 } as ChartModel, CATEGORIES, true, 10, 12, 900).depth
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
