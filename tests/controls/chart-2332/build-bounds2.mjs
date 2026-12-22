// The parts of the axis bounds and showDLblsOverMax rules that were inferred so
// far, and trendline periods. node build-bounds2.mjs
import { writeFileSync } from 'node:fs';
import { checkPackage } from '../../corpus/lib/package-check.mjs';
import { zipStored } from '../../corpus/lib/zip.mjs';
import { BLUE, GREEN, ORANGE, RED, axis, catVal, chart, deck, group, ln, secondary, ser, sp, v } from './lib.mjs';

const labels = (pos) => `<c:dLbls>${v('dLblPos', pos)}<c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>`;
const err = (val, dir = 'y') => `<c:errBars>${dir ? v('errDir', dir) : ''}<c:errBarType val="both"/><c:errValType val="fixedVal"/><c:noEndCap val="0"/><c:val val="${val}"/>${sp(ln(9525, '000000'))}</c:errBars>`;
const trend = (type, periods) => `<c:trendline>${sp(ln(12700, RED))}<c:trendlineType val="${type}"/>${periods}<c:dispRSqr val="0"/><c:dispEq val="0"/></c:trendline>`;
const UD = '<c:upDownBars><c:gapWidth val="150"/><c:upBars/><c:downBars/></c:upDownBars>';
const vals = [40, 95, 50, 5, 60], small = [30, 45, 60, 25, 70], range = { min: 20, max: 80 };
const bar = (pos, o = {}, list = vals) => group.bar([ser('bar', 0, { vals: list, color: BLUE, dLbls: labels(pos) })], [1, 2], o);
const line = (o = {}, extra = '') => group.line([ser('line', 0, { vals, color: ORANGE, w: 28575, ...o })], [1, 2], { extra });
const two = (extra) => group.line([ser('line', 0, { vals, color: ORANGE, w: 12700 }), ser('line', 1, { vals: [60, 30, 10, 60, 90], color: GREEN, w: 12700 })], [1, 2], { extra });
const cols = (list, o = {}) => group.bar([ser('bar', 0, { vals: list, color: BLUE, ...o })], [1, 2]);
const over = (list, o, ax, first = 1) => group.line(list.map((x, i) => ser('line', first + i, { vals: x, color: [ORANGE, GREEN][i], ...(i === list.length - 1 ? { errBars: err(20) } : {}) })), ax, o);
const same = (x) => [x, x, x, x, x];
const auto = catVal(), cut = catVal({}, range);
const hide = '<c:showDLblsOverMax val="0"/>';
const LABEL = 'Which labels are drawn, and where?', CUT = 'What is cut at the plot edge, and what is left out?', RANGE = 'Axis range, and position and length of the error bars.', SLOTS = 'Number of category slots, and the ends of the trendline.';
const CASES = [
  ...[['absent', ''], ['val 0', hide]].flatMap(([state, xml]) => [
    [`column, outEnd, 20 to 80; ${state}`, bar('outEnd') + cut, LABEL, xml],
    [`column, ctr, 20 to 80; ${state}`, bar('ctr') + cut, LABEL, xml],
    [`column, inBase, 20 to 80; ${state}`, bar('inBase') + cut, LABEL, xml],
    [`column, values -40 to -95, -80 to -20; ${state}`, bar('outEnd', {}, [-40, -95, -50, -5, -60]) + catVal({}, { min: -80, max: -20 }), LABEL, xml],
  ]),
  ['line with values, 20 to 80; val 0', line({ dLbls: labels('r') }) + cut, LABEL, hide],
  ['area with values, 20 to 80; val 0', group.area([ser('area', 0, { vals, color: GREEN, dLbls: labels() })], [1, 2]) + cut, LABEL, hide],
  ['stack 10+30, 30+60, 15+10, 60+30; 20 to 80; val 0', group.bar([ser('bar', 0, { vals: [10, 30, 15, 60, 40], color: BLUE, dLbls: labels('ctr') }), ser('bar', 1, { vals: [30, 60, 10, 30, 20], color: GREEN, dLbls: labels('ctr') })], [1, 2], { grouping: 'stacked' }) + cut, LABEL, hide],
  ['scatter with values, 20 to 80; val 0', group.scatter([ser('scatter', 0, { xs: [1, 2, 3, 4, 5], vals, dLbls: labels('r') })], [1, 2]) + axis('valAx', 1, 2, 'b') + axis('valAx', 2, 1, 'l', range), LABEL, hide],
  ['column, error bars 25, 20 to 80', cols(small, { errBars: err(25, null) }) + cut, CUT],
  ['scatter line, x 2 to 4, y 20 to 80', group.scatter([ser('scatter', 0, { xs: [1, 2, 3, 4, 5], vals: [30, 70, 90, 40, 60], spPr: sp(ln(28575, ORANGE)), errBars: err(1.5, 'x') + err(25) })], [1, 2]) + axis('valAx', 1, 2, 'b', { min: 2, max: 4 }) + axis('valAx', 2, 1, 'l', range), CUT],
  ['line, drop lines, 20 to 80', line({}, `<c:dropLines>${sp(ln(12700, '000000'))}</c:dropLines>`) + cut, CUT],
  ['high-low lines, up/down bars, 20 to 80', two(`<c:hiLowLines>${sp(ln(12700, '000000'))}</c:hiLowLines>${UD}`) + cut, CUT],
  ['stacked lines 50 and 45 over columns, error 20', cols([40, 50, 60, 50, 40]) + over([same(50), same(45)], { grouping: 'stacked' }, [1, 2]) + auto, RANGE],
  ['line 60 over columns, error 20, 20 to 70', cols([40, 50, 60, 50, 40]) + over([same(60)], {}, [1, 2]) + catVal({}, { min: 20, max: 70 }), CUT],
  ['line 60 on a secondary axis, error 20', cols([40, 50, 60, 50, 40]) + over([same(60)], {}, [3, 4]) + auto + secondary(), RANGE],
  ['line trend, forward 2', line({ vals: small, trendline: trend('linear', v('forward', 2)) }) + auto, SLOTS],
  ['line trend, forward 0.5, backward 0.5', line({ vals: small, trendline: trend('linear', v('forward', 0.5) + v('backward', 0.5)) }) + auto, SLOTS],
  ['column trend, forward 1.5', cols(small, { trendline: trend('linear', v('forward', 1.5)) }) + auto, SLOTS],
  ['line trend, forward 2, midCat', line({ vals: small, trendline: trend('linear', v('forward', 2)) }) + catVal({}, { between: 'midCat' }), SLOTS],
];
const file = 'chart-2332-bounds2.pptx';
const list = CASES.map(([label, plot, question, hidden = ''], i) => ({
  id: `bounds2-${String(i + 1).padStart(2, '0')}`, label, question,
  xml: chart(plot).replace('<c:dispBlanksAs val="gap"/>', `$&${hidden}`),
}));
const bytes = zipStored(deck('Beyond the axis bounds, part 2', list));
checkPackage(bytes);
writeFileSync(new URL(file, import.meta.url), bytes);
const index = list.map(({ id, label, question }, i) => ({ id, file, slide: Math.floor(i / 12) + 1, row: Math.floor(i % 12 / 4) + 1, column: i % 4 * 3 + 1, parameter: label, question }));
writeFileSync(new URL('cases-bounds2.json', import.meta.url), `${JSON.stringify(index, null, 2)}\n`);
console.log(index.length, 'charts');
