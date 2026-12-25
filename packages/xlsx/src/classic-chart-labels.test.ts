import { readFileSync } from 'node:fs';
import { beforeAll, expect, it } from 'vitest';
import { renderChart } from '@silurus/ooxml-core';
// @ts-ignore — shared synthetic ZIP fixture is a plain JavaScript module.
import { classicChartXlsxBytes } from '../../../tests/fixtures/secondary-bar-combo-xlsx.mjs';
import { initSync, XlsxArchive } from './wasm/xlsx_parser.js';
import type { Worksheet } from './types.js';
import { ensureClassicChartRenderer } from '@silurus/ooxml-core';

// These tests call synchronous paint internals directly; production paint
// entries await the lazily loaded chart renderer first (core
// classic-chart-runtime).
beforeAll(() => ensureClassicChartRenderer());

beforeAll(() => {
  initSync({ module: new Uint8Array(readFileSync(new URL('./wasm/xlsx_parser_bg.wasm', import.meta.url))) });
});

const RECT = { x: 0, y: 0, w: 640, h: 360 };
const ns = 'http://schemas.openxmlformats.org/drawingml/2006/';

function classicChart(
  categories: number[],
  values: number[],
  { dateUnits = '', trendline = '', crossBetween = 'midCat', column = false } = {},
): string {
  const numLit = (numbers: number[]) => '<c:numLit><c:formatCode>General</c:formatCode>'
    + `<c:ptCount val="${numbers.length}"/>`
    + numbers.map((value, index) => `<c:pt idx="${index}"><c:v>${value}</c:v></c:pt>`).join('')
    + '</c:numLit>';
  const categoryAxis = dateUnits ? 'dateAx' : 'catAx';
  const chartType = column ? 'barChart' : 'lineChart';
  const seriesStyle = column
    ? '<a:solidFill><a:srgbClr val="4472C4"/></a:solidFill>'
    : '<a:ln><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></a:ln>';
  return `<c:chartSpace xmlns:c="${ns}chart" xmlns:a="${ns}main"><c:chart><c:plotArea>
    <c:${chartType}>${column ? '<c:barDir val="col"/>' : ''}<c:grouping val="${column ? 'clustered' : 'standard'}"/><c:varyColors val="0"/>
    <c:ser><c:idx val="0"/><c:order val="0"/>
      <c:spPr>${seriesStyle}</c:spPr>
      ${column ? '' : '<c:marker><c:symbol val="none"/></c:marker>'}${trendline}
      <c:cat>${numLit(categories)}</c:cat><c:val>${numLit(values)}</c:val>${column ? '' : '<c:smooth val="0"/>'}
    </c:ser>${column ? '<c:gapWidth val="0"/>' : ''}<c:axId val="1"/><c:axId val="2"/></c:${chartType}>
    <c:${categoryAxis}><c:axId val="1"/><c:scaling/><c:delete val="0"/><c:axPos val="b"/>
      <c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="none"/><c:tickLblPos val="nextTo"/>
      <c:spPr><a:ln><a:solidFill><a:srgbClr val="123456"/></a:solidFill></a:ln></c:spPr>
      <c:crossAx val="2"/>${dateUnits}</c:${categoryAxis}>
    <c:valAx><c:axId val="2"/><c:scaling/><c:delete val="0"/><c:axPos val="l"/><c:tickLblPos val="none"/>
      <c:crossAx val="1"/><c:crossBetween val="${crossBetween}"/></c:valAx>
  </c:plotArea></c:chart></c:chartSpace>`;
}

function paint(xml: string, regionalFormat?: string) {
  const archive = new XlsxArchive(classicChartXlsxBytes(xml), undefined, undefined, undefined);
  try {
    archive.parse();
    archive.open_sheet_cursor(0, 'Combo');
    const decoder = new TextDecoder();
    for (let pull = 0; pull < 4; pull++) {
      const unit = JSON.parse(decoder.decode(archive.pull_sheet_cursor(128))) as
        | { kind: 'preview' | 'rows' } | { kind: 'finished'; worksheet: Worksheet };
      if (unit.kind !== 'finished') continue;

      const textCalls: Array<{ text: string; x: number; y: number; width: number }> = [];
      const seriesPoints: Array<{ x: number; y: number }> = [];
      const columns: Array<{ x: number; width: number }> = [];
      const categoryAxis: typeof seriesPoints = [];
      let path: typeof seriesPoints = [];
      const state = {
        fillStyle: '',
        strokeStyle: '',
        measureText: (text: string) => ({ width: text.length * 4 }),
        fillText: (text: string, x: number, y: number) => textCalls.push({ text, x, y, width: state.measureText(text).width }),
        beginPath: () => { path = []; },
        moveTo: (x: number, y: number) => path.push({ x, y }),
        lineTo: (x: number, y: number) => path.push({ x, y }),
        stroke: () => {
          if (state.strokeStyle === '#4472C4') seriesPoints.push(...path);
          if (state.strokeStyle === '#123456') categoryAxis.push(...path);
        },
        fillRect: (x: number, _y: number, width: number) => {
          if (state.fillStyle === '#4472C4') columns.push({ x, width });
        },
      };
      const ctx = new Proxy(state, {
        get: (target, key) => Reflect.get(target, key) ?? (() => undefined),
      }) as unknown as CanvasRenderingContext2D;
      renderChart(ctx, unit.worksheet.charts[0].chart, RECT, 4 / 3, undefined, undefined, undefined, undefined, undefined, regionalFormat);
      return { textCalls, seriesPoints, columns, categoryAxis };
    }
    throw new Error('worksheet did not finish');
  } finally {
    archive.free();
  }
}

const dates = [36526, 36526.5, 36527, 36527.5, 36528];
const values = [0, 12, 24, 36, 48];
const dateUnits = (majorUnit: number) =>
  `<c:baseTimeUnit val="days"/><c:majorUnit val="${majorUnit}"/><c:majorTimeUnit val="days"/>`;

it.each([
  { crossBetween: 'midCat', column: false },
  { crossBetween: 'between', column: false },
  { crossBetween: 'between', column: true },
])('groups half-day categories by day with $crossBetween (column=$column)', ({ crossBetween, column }) => {
  const { textCalls: labels, seriesPoints, columns, categoryAxis } = paint(classicChart(dates, values, {
    dateUnits: dateUnits(0.5),
    crossBetween,
    column,
  }));
  expect(labels.map(label => label.text)).toEqual(['36526', '36527', '36528']);
  expect(new Set(labels.map(label => label.x)).size).toBe(3);
  for (let index = 1; index < labels.length; index++) {
    const previous = labels[index - 1];
    const current = labels[index];
    expect(previous.x + previous.width / 2).toBeLessThanOrEqual(current.x - current.width / 2);
  }

  const centers = column ? columns.map(bar => bar.x + bar.width / 2) : seriesPoints.map(point => point.x);
  expect(centers).toHaveLength(column ? 4 : 5); // The zero-valued column has no painted bar.
  if (!column) expect(centers[0]).toBe(centers[1]);
  expect(centers[column ? 1 : 2]).toBe(centers[column ? 2 : 3]);

  if (crossBetween === 'between') {
    expect(categoryAxis).toHaveLength(2);
    const slotWidth = (categoryAxis[1].x - categoryAxis[0].x) / 3;
    const slots = column ? [0, 1, 1, 2] : [0, 0, 1, 1, 2];
    centers.forEach((center, index) => {
      expect(center).toBeCloseTo(categoryAxis[0].x + (slots[index] + 0.5) * slotWidth);
    });
    for (const bar of columns) expect(bar.width).toBeCloseTo(slotWidth);
  } else {
    centers.forEach((center, index) => expect(center).toBeCloseTo(labels[Math.floor(index / 2)].x));
  }
});

it('keeps an authored two-day major interval', () => {
  const { textCalls } = paint(classicChart(dates, values, { dateUnits: dateUnits(2) }));
  expect(textCalls.map(label => label.text)).toEqual(['36526', '36528']);
});

it.each([undefined, 'square'])('paints the entire equation and R² for position-only layout (wrap=%s)', wrap => {
  const wrapAttr = wrap ? ` wrap="${wrap}"` : '';
  const trendline = `<c:trendline><c:trendlineType val="linear"/><c:dispRSqr val="1"/><c:dispEq val="1"/>
    <c:trendlineLbl><c:layout><c:manualLayout><c:xMode val="edge"/><c:yMode val="edge"/>
      <c:x val="0.125"/><c:y val="0.25"/></c:manualLayout></c:layout>
      <c:txPr><a:bodyPr lIns="0"${wrapAttr}/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="800"/></a:pPr></a:p></c:txPr>
    </c:trendlineLbl></c:trendline>`;
  const { textCalls } = paint(classicChart([1, 2, 3, 4], [3, 3, 5, 6], { trendline }));
  const labels = textCalls.filter(call => call.text.startsWith('y = ') || call.text.startsWith('R² = '));
  expect(labels.map(call => call.text)).toEqual(['y = 1.1x + 1.5', 'R² = 0.8963']);
  // Centred lines; the longer one starts at the authored place.
  expect(labels[0].x - labels[0].width / 2).toBeCloseTo(RECT.w / 8);
  expect(labels[1].x).toBe(labels[0].x);
  expect(labels[0].y).toBeCloseTo(RECT.h / 4 + 4.8);
  expect(labels[1].y - labels[0].y).toBeCloseTo(12.8);
});


it('paints chart axis numbers using the supplied regional format', () => {
  const xml = classicChart([1234.5, 5678.9], [1, 2]).replace('formatCode="General"', 'formatCode="#,##0.00"');
  expect(paint(xml, 'de-DE').textCalls.map(call => call.text)).toContain('1.234,50');
  expect(paint(xml, 'fr-FR').textCalls.map(call => call.text)).toContain('1\u202f234,50');
});


it('paints a date axis using the section locale instead of the workbook locale', () => {
  const xml = classicChart([46_351, 46_352], [1, 2], { dateUnits: dateUnits(1) })
    .replace('formatCode="General"', 'formatCode="[$-fr-FR]dddd"');
  expect(paint(xml, 'de-DE').textCalls.map(call => call.text)).toEqual(expect.arrayContaining(['mercredi', 'jeudi']));
});
