// Which category slots c:forward and c:backward of a trendline add, and where
// the trendline ends. node build-trend.mjs
import { writeFileSync } from 'node:fs';
import { checkPackage } from '../../corpus/lib/package-check.mjs';
import { zipStored } from '../../corpus/lib/zip.mjs';
import { BLUE, GREEN, ORANGE, RED, VIOLET, axis, catVal, chart, deck, group, ln, secondary, ser, sp, v } from './lib.mjs';

const trend = (f, b, type = 'linear', color = RED) => `<c:trendline>${sp(ln(12700, color))}<c:trendlineType val="${type}"/>${v('forward', f)}${v('backward', b)}<c:dispRSqr val="0"/><c:dispEq val="0"/></c:trendline>`;
const A = [30, 45, 60, 25, 70], B = [20, 25, 20, 40, 35];
const one = (kind, f, b, o = {}, i = 0) => ser(kind, i, { vals: A, color: { line: ORANGE, bar: BLUE, area: GREEN }[kind], trendline: trend(f, b, o.type), ...o });
const G = (kind, f, b, o = {}, g = {}) => group[kind]([one(kind, f, b, o)], [1, 2], g);
const cv = catVal(), mid = catVal({}, { between: 'midCat' });
const D = [45000, 45001, 45002, 45003, 45004], GAP = [45000, 45001, 45003, 45006, 45007], M = [44927, 44958, 44986, 45017, 45047];
const date = (o = {}, between = 'between') => axis('dateAx', 1, 2, 'b', { code: 'm/d', ...o }) + axis('valAx', 2, 1, 'l', { between });
const dl = (dates, f, b, o = {}) => G('line', f, b, { dates, dateCode: 'm/d', ...o });
const S = 'Number of category slots, and the ends of the trendline.', C = [
  ...[0.4, 0.5, 0.6, 1, 1.4, 1.5, 1.6].map((f) => [`line, forward ${f}`, G('line', f) + cv]),
  ...[0.6, 1, 1.5, 2].map((b) => [`line, backward ${b}`, G('line', null, b) + cv]),
  ['line, forward 1, backward 2', G('line', 1, 2) + cv],
  ...[[0.5], [1], [1.5], [null, 0.5], [null, 1], [null, 1.5], [1, 1]].map(([f, b]) => [`line midCat, forward ${f ?? 0}, backward ${b ?? 0}`, G('line', f, b) + mid]),
  ['column, forward 2', G('bar', 2) + cv], ['column, backward 2', G('bar', null, 2) + cv], ['column, forward 0.5, backward 0.5', G('bar', 0.5, 0.5) + cv],
  ['bar, forward 2, backward 1', group.bar([one('bar', 2, 1)], [1, 2], { dir: 'bar' }) + axis('catAx', 1, 2, 'l') + axis('valAx', 2, 1, 'b')],
  ['area midCat, forward 2', G('area', 2) + mid], ['area between, forward 2, backward 1', G('area', 2, 1) + cv], ['area midCat, backward 1.5', G('area', null, 1.5) + mid],
  ['two lines, forward 1 and 3, backward 2 and 0', group.line([one('line', 1, 2), one('line', 3, null, { vals: B, color: VIOLET }, 1)], [1, 2]) + cv],
  ['column and line, line forward 2', group.bar([ser('bar', 0, { vals: B, color: BLUE })], [1, 2]) + group.line([one('line', 2, null, {}, 1)], [1, 2]) + cv],
  ['column and secondary line, line forward 2', group.bar([ser('bar', 0, { vals: B, color: BLUE })], [1, 2]) + group.line([one('line', 2, null, {}, 1)], [3, 4]) + cv + secondary()],
  ['line, last value blank, forward 1', G('line', 1, null, { vals: [30, 45, 60, 25, null] }) + cv],
  ['line, first value blank, backward 1', G('line', null, 1, { vals: [null, 45, 60, 25, 70] }) + cv],
  ['line, exponential, forward 2, backward 1', G('line', 2, 1, { type: 'exp' }) + cv],
  ['line, axis reversed, forward 2', G('line', 2) + catVal({ orient: 'maxMin' })],
  ['column, category gridlines, forward 2', G('bar', 2) + catVal({ grid: '<c:majorGridlines/>' })],
  ['line, dates, forward 2', dl(D, 2) + date()], ['line, dates, backward 2', dl(D, null, 2) + date()], ['line, dates, forward 1.5', dl(D, 1.5) + date()],
  ['line, dates with gaps, forward 2, backward 1', dl(GAP, 2, 1) + date()], ['line, dates midCat, forward 2', dl(D, 2) + date({}, 'midCat')],
  ['line, months, forward 2', dl(M, 2, null, { dateCode: 'mmm' }) + date({ base: 'months', code: 'mmm' })], ['column, dates, forward 2', G('bar', 2, null, { dates: D, dateCode: 'm/d' }) + date()],
  ['line, dates, maximum authored, forward 2', dl(D, 2) + date({ min: 45000, max: 45005 })],
];
const file = 'chart-2332-trend.pptx';
const list = C.map(([label, plot], i) => ({ id: `trend-${String(i + 1).padStart(2, '0')}`, label, xml: chart(plot) }));
const bytes = zipStored(deck('Periods of trendlines', list));
checkPackage(bytes);
writeFileSync(new URL(file, import.meta.url), bytes);
const index = list.map(({ id, label }, i) => ({ id, file, slide: Math.floor(i / 12) + 1, row: Math.floor(i % 12 / 4) + 1, column: i % 4 * 3 + 1, parameter: label, question: S }));
writeFileSync(new URL('cases-trend.json', import.meta.url), `${JSON.stringify(index, null, 2)}\n`);
console.log(index.length, 'charts');
