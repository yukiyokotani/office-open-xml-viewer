// What trend-*.pptx leaves open: axis crossings, equations, skips, data tables.
// node build-trend2.mjs
import { writeFileSync } from 'node:fs';
import { checkPackage } from '../../corpus/lib/package-check.mjs';
import { zipStored } from '../../corpus/lib/zip.mjs';
import { BLUE, GREEN, ORANGE, RED, VIOLET, axis, catVal, chart, deck, group, ln, secondary, ser, sp, v } from './lib.mjs';

const trend = (f, b, o = {}) => `<c:trendline>${sp(ln(12700, RED))}<c:trendlineType val="${o.type ?? 'linear'}"/>${o.type === 'movingAvg' ? v('period', 2) : ''}${v('forward', f)}${v('backward', b)}<c:dispRSqr val="0"/><c:dispEq val="${o.eq ? 1 : 0}"/>${o.eq ? '<c:trendlineLbl><c:numFmt formatCode="0.000" sourceLinked="0"/></c:trendlineLbl>' : ''}</c:trendline>`;
const A = [30, 45, 60, 25, 70], B = [20, 25, 20, 40, 35];
const one = (kind, f, b, o = {}, i = 0) => ser(kind, i, { vals: A, color: { line: ORANGE, bar: BLUE, area: GREEN }[kind], trendline: trend(f, b, o), ...o });
const G = (kind, f, b, o = {}, g = {}) => group[kind]([one(kind, f, b, o)], [1, 2], g);
const val = (o) => catVal({}, o);
const D = [45000, 45001, 45003, 45006, 45007], M = [44927, 44958, 44986, 45017, 45047];
const dated = (kind, f, b, o = {}, cat = {}, value = {}) => G(kind, f, b, { dates: D, dateCode: 'm/d', ...o }) + axis('dateAx', 1, 2, 'b', { code: 'm/d', ...cat }) + axis('valAx', 2, 1, 'l', value);
const skip = (xml, tag, n) => xml.replace('<c:noMultiLvlLbl', `<c:${tag} val="${n}"/><c:noMultiLvlLbl`);
const table = (plot) => chart(plot).replace('</c:plotArea>', '<c:dTable><c:showHorzBorder val="1"/><c:showVertBorder val="1"/><c:showOutline val="1"/><c:showKeys val="0"/></c:dTable></c:plotArea>');
const X = 'Position of the value axis and its labels.', S = 'Number of category slots, and the ends of the trendline.', E = 'Equation and course of the trendline.';
const C = [
  ['line, backward 3', G('line', null, 3) + catVal(), X],
  ['line midCat, backward 2', G('line', null, 2) + val({ between: 'midCat' }), X],
  ['line, backward 2, crosses min', G('line', null, 2) + val({ crosses: 'min' }), X],
  ['line, backward 2, forward 1, crosses max', G('line', 1, 2) + val({ crosses: 'max' }), X],
  ['line, backward 1, crossesAt 1', G('line', null, 1) + val({ at: 1 }), X],
  ['line, backward 2, crossesAt 3', G('line', null, 2) + val({ at: 3 }), X],
  ['line midCat, backward 1, crossesAt 1', G('line', null, 1) + val({ between: 'midCat', at: 1 }), X],
  ['line, backward 2, labels low', G('line', null, 2) + val({ lbl: 'low' }), X],
  ['line, backward 2, axis reversed', G('line', null, 2) + catVal({ orient: 'maxMin' }), X],
  ['bar, backward 2', group.bar([one('bar', null, 2)], [1, 2], { dir: 'bar' }) + axis('catAx', 1, 2, 'l') + axis('valAx', 2, 1, 'b'), X],
  ['line, value axis deleted, backward 2', G('line', null, 2) + val({ hidden: true }), X],
  ['line, dates, backward 2, crossesAt day 3', dated('line', null, 2, {}, {}, { at: 45002 }), X],
  ['line, equation', G('line', null, null, { eq: 1 }) + catVal(), E],
  ['column, equation', G('bar', null, null, { eq: 1 }) + catVal(), E],
  ['line, logarithmic, equation, backward 0.5', G('line', null, 0.5, { eq: 1, type: 'log' }) + catVal(), E],
  ['line, power, equation, forward 1', G('line', 1, null, { eq: 1, type: 'power' }) + catVal(), E],
  ['line, dates, equation', dated('line', null, null, { eq: 1 }), E],
  ['line, months, equation', dated('line', null, null, { eq: 1, dates: M }, { base: 'months' }), E],
  ['line, dates, exponential, equation, forward 1', dated('line', 1, null, { eq: 1, type: 'exp' }), E],
  ['line, dates, moving average', dated('line', null, null, { type: 'movingAvg' }), E],
  ['line, moving average with forward 2', G('line', 2, null, { type: 'movingAvg' }) + catVal(), S],
  ['line, tick marks every 2nd, backward 1, forward 1', skip(G('line', 1, 1) + catVal(), 'tickMarkSkip', 2), S],
  ['line, labels every 2nd, backward 1', skip(G('line', null, 1) + catVal(), 'tickLblSkip', 2), S],
  ['column with data table, forward 1, backward 1', table(G('bar', 1, 1) + catVal()), S, 1],
  ['line, blanks as zero, last blank, forward 1', chart(G('line', 1, null, { vals: [30, 45, 60, 25, null] }) + catVal()).replace('<c:dispBlanksAs val="gap"/>', '<c:dispBlanksAs val="zero"/>'), S, 1],
  ['column, secondary line forward 2, both category axes shown', group.bar([ser('bar', 0, { vals: B, color: BLUE })], [1, 2]) + group.line([one('line', 2, null, {}, 1)], [3, 4]) + catVal() + secondary({ hidden: false, lbl: 'high' }), S],
  ['column forward 1, secondary line forward 2', group.bar([one('bar', 1, null, { vals: B })], [1, 2]) + group.line([one('line', 2, null, {}, 1)], [3, 4]) + catVal() + secondary(), S],
  ['stacked columns, trendline of the line, forward 1', group.bar([ser('bar', 0, { vals: B }), ser('bar', 1, { vals: B, color: VIOLET })], [1, 2], { grouping: 'stacked' }) + group.line([one('line', 1, null, {}, 2)], [1, 2]) + catVal(), S],
  ['stock with trendline of the close, forward 2', group.stock([[50, 60, 70, 45, 75], [20, 30, 40, 15, 50], A].map((vals, i) => ser('stock', i, { vals, trendline: i === 2 ? trend(2) : '' })), [1, 2], { extra: '<c:hiLowLines/>' }) + catVal(), S],
  ['line, 30 categories, forward 0.5', G('line', 0.5, null, { cats: Array.from({ length: 30 }, (_, i) => i + 1), vals: Array.from({ length: 30 }, (_, i) => 20 + i) }) + catVal(), S],
];
const file = 'chart-2332-trend2.pptx';
const list = C.map(([label, plot, question, whole], i) => ({ id: `trend2-${String(i + 1).padStart(2, '0')}`, label, question, xml: whole ? plot : chart(plot) }));
const bytes = zipStored(deck('Periods of trendlines, part 2', list));
checkPackage(bytes);
writeFileSync(new URL(file, import.meta.url), bytes);
const index = list.map(({ id, label, question }, i) => ({ id, file, slide: Math.floor(i / 12) + 1, row: Math.floor(i % 12 / 4) + 1, column: i % 4 * 3 + 1, parameter: label, question }));
writeFileSync(new URL('cases-trend2.json', import.meta.url), `${JSON.stringify(index, null, 2)}\n`);
console.log(index.length, 'charts');
