// Equations of every trendline type, value axes that cross at a date, and two
// visible category axes on one side.
// node build-trend3.mjs
import { writeFileSync } from 'node:fs';
import { checkPackage } from '../../corpus/lib/package-check.mjs';
import { zipStored } from '../../corpus/lib/zip.mjs';
import { BLUE, GREEN, ORANGE, RED, axis, catVal, chart, deck, group, ln, richTitle, secondary, ser, sp, v } from './lib.mjs';

const trend = (type, o = {}) => `<c:trendline>${sp(ln(12700, RED))}<c:trendlineType val="${type}"/>${v('order', o.order)}${v('intercept', o.at)}<c:dispRSqr val="${o.r2 ? 1 : 0}"/><c:dispEq val="1"/><c:trendlineLbl><c:numFmt formatCode="${o.code ?? 'General'}" sourceLinked="0"/></c:trendlineLbl></c:trendline>`;
const A = [30, 45, 60, 25, 70], DOWN = [70, 42, 30, 26, 20], B = [20, 25, 20, 40, 35];
const eq = (type, o = {}, kind = 'line') => group[kind]([ser(kind, 0, { vals: o.vals ?? A, color: { line: ORANGE, bar: BLUE }[kind], trendline: trend(type, o) })], [1, 2]) + catVal();
const D = [45000, 45001, 45003, 45006, 45007], M = [44927, 44958, 44986, 45017, 45047];
const dated = (kind, value, cat = {}, dates = D) => group[kind]([ser(kind, 0, { vals: A, color: { line: ORANGE, bar: BLUE, area: GREEN }[kind], dates, dateCode: 'm/d' })], [1, 2]) + axis('dateAx', 1, 2, 'b', { code: 'm/d', ...cat }) + axis('valAx', 2, 1, 'l', value);
const both = (cat, kind = 'line', val = {}) => group.bar([ser('bar', 0, { vals: B, color: BLUE })], [1, 2]) + group[kind]([ser(kind, 1, { vals: A, color: { line: ORANGE, area: GREEN }[kind], cats: ['K', 'L', 'M', 'N', 'O'] })], [3, 4]) + catVal() + secondary({ hidden: false, ...cat }, val);
const periods = (f, b) => `<c:trendline>${sp(ln(12700, RED))}<c:trendlineType val="linear"/>${v('forward', f)}${v('backward', b)}<c:dispRSqr val="0"/><c:dispEq val="0"/></c:trendline>`;
const G = 'Which slots have gridlines and tick marks, and where does the trendline end?', E = 'Text of the equation, and the value of R squared.', X = 'Position of the value axis and its labels.', T = 'Places of both category axes and their labels, and the bottom of the plot.';
const C = [
  ['polynomial 2', eq('poly', { order: 2 }), E],
  ['polynomial 3, 0.000, R2', eq('poly', { order: 3, code: '0.000', r2: 1 }), E],
  ['polynomial 2, intercept 10, 0.000, R2', eq('poly', { order: 2, at: 10, code: '0.000', r2: 1 }), E],
  ['column, polynomial 4, 0.00', eq('poly', { order: 4, code: '0.00' }, 'bar'), E],
  ['exponential', eq('exp'), E],
  ['exponential, falling, 0.000, R2', eq('exp', { vals: DOWN, code: '0.000', r2: 1 }), E],
  ['exponential, intercept 20, 0.000, R2', eq('exp', { at: 20, code: '0.000', r2: 1 }), E],
  ['logarithmic', eq('log'), E],
  ['logarithmic, falling, 0.000, R2', eq('log', { vals: DOWN, code: '0.000', r2: 1 }), E],
  ['power', eq('power'), E],
  ['power, falling, 0.000, R2', eq('power', { vals: DOWN, code: '0.000', r2: 1 }), E],
  ['linear, intercept 0', eq('linear', { at: 0, r2: 1 }), E],
  ['linear, y = x', eq('linear', { vals: [1, 2, 3, 4, 5] }), E],
  ['linear, y = -x + 9', eq('linear', { vals: [8, 7, 6, 5, 4] }), E],
  ['linear, constant values', eq('linear', { vals: [5, 5, 5, 5, 5], r2: 1 }), E],
  ['linear, large values, #,##0.0', eq('linear', { vals: A.map(x => x * 98765), code: '#,##0.0' }), E],
  ['linear, large values, General', eq('linear', { vals: A.map(x => x * 98765.4321) }), E],
  ['linear, small values, General', eq('linear', { vals: A.map(x => x / 9876543) }), E],
  ['exponential with a zero value', eq('exp', { vals: [30, 45, 0, 25, 70] }), E],
  ['power, 0', eq('power', { code: '0' }), E],
  ['line, dates, crossesAt inside', dated('line', { at: 45002 }), X],
  ['line, dates midCat, crossesAt inside', dated('line', { at: 45002, between: 'midCat' }), X],
  ['column, dates, crossesAt inside', dated('bar', { at: 45002 }), X],
  ['area, dates midCat, crossesAt inside', dated('area', { at: 45002, between: 'midCat' }), X],
  ['line, dates, crossesAt before the first', dated('line', { at: 44990 }), X],
  ['line, dates, crossesAt after the last', dated('line', { at: 45020 }), X],
  ['line, dates, crossesAt the last', dated('line', { at: 45007 }), X],
  ['line, dates reversed, crossesAt inside', dated('line', { at: 45002 }, { orient: 'maxMin' }), X],
  ['line, months, crossesAt in mid-March', dated('line', { at: 45000 }, { base: 'months' }, M), X],
  ['line, dates, crosses max', dated('line', { crosses: 'max' }), X],
  ['both category axes at the bottom, labels next to', both({}), T],
  ['both category axes at the bottom, second labels low', both({ lbl: 'low' }), T],
  ['both category axes at the bottom, second labels none', both({ lbl: 'none' }), T],
  ['both category axes at the bottom, second crosses max', both({ crosses: 'max' }), T],
  ['secondary area, both category axes at the bottom', both({}, 'area'), T],
  ['both category axes at the bottom, titles', both({}).replace(/(<c:axPos val="b"\/>)/g, `$1${richTitle('Title')}`), T],
  ['column, category gridlines and minor ticks, backward 2, forward 1', group.bar([ser('bar', 0, { vals: A, color: BLUE, trendline: periods(1, 2) })], [1, 2]) + catVal({ grid: '<c:majorGridlines/>', minorTick: 'out' }), G],
  ['line midCat, category gridlines, backward 2', group.line([ser('line', 0, { vals: A, color: ORANGE, trendline: periods(null, 2) })], [1, 2]) + catVal({ grid: '<c:majorGridlines/>' }, { between: 'midCat' }), G],
  ['column with a scatter trendline, forward 2', group.bar([ser('bar', 0, { vals: A, color: BLUE })], [1, 2]) + group.scatter([ser('scatter', 1, { xs: [1, 2, 3], vals: B.slice(0, 3), color: ORANGE, trendline: periods(2, 1) })], [3, 4]) + catVal() + axis('valAx', 4, 3, 'r', { crosses: 'max' }) + axis('valAx', 3, 4, 't', { crosses: 'max' }), G],
  ['line, 400 days, forward 730', group.line([ser('line', 0, { vals: Array.from({ length: 400 }, (_, i) => 20 + i % 40), dates: Array.from({ length: 400 }, (_, i) => 45000 + i), color: ORANGE, trendline: periods(730) })], [1, 2]) + axis('dateAx', 1, 2, 'b', { code: 'm/d/yy' }) + axis('valAx', 2, 1, 'l'), G],
];
const file = 'chart-2332-trend3.pptx';
const list = C.map(([label, plot, question], i) => ({ id: `trend3-${String(i + 1).padStart(2, '0')}`, label, question, xml: chart(plot) }));
const bytes = zipStored(deck('Trendline equations, dates, category axes', list));
checkPackage(bytes);
writeFileSync(new URL(file, import.meta.url), bytes);
const index = list.map(({ id, label, question }, i) => ({ id, file, slide: Math.floor(i / 12) + 1, row: Math.floor(i % 12 / 4) + 1, column: i % 4 * 3 + 1, parameter: label, question }));
writeFileSync(new URL('cases-trend3.json', import.meta.url), `${JSON.stringify(index, null, 2)}\n`);
console.log(index.length, 'charts');
