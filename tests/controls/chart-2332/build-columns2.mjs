// Column groups on two visible category axes.
// node build-columns2.mjs
import { writeFileSync } from 'node:fs';
import { checkPackage } from '../../corpus/lib/package-check.mjs';
import { zipStored } from '../../corpus/lib/zip.mjs';
import { BLUE, GREEN, ORANGE, RED, VIOLET, catVal, chart, deck, group, ln, secondary, ser, sp, v } from './lib.mjs';

const K = ['K', 'L', 'M', 'N', 'O'];
const first = (o = {}, g = {}) => group.bar([
  ser('bar', 0, { vals: [20, 25, 20, 40, 35], color: BLUE, ...o }), ser('bar', 1, { vals: [10, 30, 25, 15, 20], color: ORANGE, ...o }),
], [1, 2], g);
const second = (o = {}, g = {}) => group.bar([
  ser('bar', 2, { vals: [300, 450, 600, 250, 700], color: GREEN, cats: K, ...o }), ser('bar', 3, { vals: [200, 100, 300, 350, 150], color: RED, cats: K, ...o }),
], [3, 4], g);
const one = (vals, o = {}, g = {}) => group.bar([ser('bar', 2, { vals, color: GREEN, cats: K.slice(0, vals.length), ...o })], [3, 4], g);
const single = (vals, o = {}) => group.bar([ser('bar', 0, { vals, color: BLUE, cats: ['A', 'B', 'C', 'D', 'E'].slice(0, vals.length), ...o })], [1, 2]);
const line = (ax, vals) => group.line([ser('line', 4, { vals, color: VIOLET, cats: ax[0] === 3 ? K : undefined })], ax);
const axes = (cat = {}, val = {}, cat1 = {}, val1 = {}) => catVal(cat1, val1) + secondary({ hidden: false, ...cat }, val);
const overlap = (xml, gap, by) => xml.replace(/<c:gapWidth val="\d+"\/>/, `${v('gapWidth', gap)}${v('overlap', by)}`);
const dLbls = '<c:dLbls><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>';
const trendline = `<c:trendline>${sp(ln(12700, '000000'))}<c:trendlineType val="linear"/>${v('forward', 1)}<c:dispRSqr val="0"/><c:dispEq val="0"/></c:trendline>`;
const errBars = `<c:errBars><c:errBarType val="both"/><c:errValType val="fixedVal"/><c:noEndCap val="0"/>${v('val', 100)}${sp(ln(9525, '000000'))}</c:errBars>`;
const W = 'Left edge and width of the columns of each group, and which group covers the other.', B = 'Where the columns of the second group start, and the places of both category axes.';
const O = 'Order in which the groups cover each other, and order of the legend.';
const S = [300, 450, 600, 250, 700], N = [-200, 450, 600, -150, 700];
const C = [
  ['clustered and clustered', first() + second() + axes(), W],
  ['clustered and stacked', first() + second({}, { grouping: 'stacked' }) + axes(), W],
  ['stacked and stacked', first({}, { grouping: 'stacked' }) + second({}, { grouping: 'stacked' }) + axes(), W],
  ['clustered and percent', first() + second({}, { grouping: 'percentStacked' }) + axes(), W],
  ['percent and percent', first({}, { grouping: 'percentStacked' }) + second({}, { grouping: 'percentStacked' }) + axes(), W],
  ['gap 50 overlap 40, gap 200 overlap -50', overlap(first(), 50, 40) + overlap(second(), 200, -50) + axes(), W],
  ['5 and 3 categories', single([20, 25, 20, 40, 35]) + one(S.slice(0, 3)) + axes(), W],
  ['3 and 5 categories', single([20, 25, 20]) + one(S) + axes(), W],
  ['5 and 3 categories, second axis at the top', single([20, 25, 20, 40, 35]) + one(S.slice(0, 3)) + axes({ crosses: 'max' }), W],
  ['5 categories and 3 on the same list', single([20, 25, 20, 40, 35]) + one(S.slice(0, 3), { cats: K }) + axes(), W],
  ['second group first in the file, legend', second() + first() + axes(), O, 1],
  ['line on the first axes, legend', first() + second() + line([1, 2], [15, 38, 30, 20, 10]) + axes(), O, 1],
  ['line on the second axes, legend', first() + second() + line([3, 4], S.map(x => 750 - x)) + axes(), O, 1],
  ['negative values on the second axis', single([20, 25, 20, 40, 35]) + one(N) + axes(), B],
  ['negative on the second axis, second labels low', single([20, 25, 20, 40, 35]) + one(N) + axes({ lbl: 'low' }), B],
  ['negative on the first axis', single([20, -15, 20, 40, -10]) + one(S) + axes(), B],
  ['negative on both, labels low', single([20, -15, 20, 40, -10]) + one(N) + axes({ lbl: 'low' }, {}, { lbl: 'low' }), B],
  ['second axis crosses at 400', single([20, 25, 20, 40, 35]) + one(S) + axes({ at: 400 }), B],
  ['second value axis reversed', single([20, 25, 20, 40, 35]) + one(S) + axes({}, { orient: 'maxMin' }), B],
  ['second midCat', single([20, 25, 20, 40, 35]) + one(S) + axes({}, { between: 'midCat' }), W],
  ['both midCat', single([20, 25, 20, 40, 35]) + one(S) + axes({}, { between: 'midCat' }, {}, { between: 'midCat' }), W],
  ['data labels on both groups', single([20, 25, 20, 40, 35], { dLbls }) + one(S, { dLbls }) + axes(), 'Whether the columns of the second group cover the labels of the first.'],
  ['second group with a trendline, forward 1, and error bars', single([20, 25, 20, 40, 35]) + one(S, { trendline, errBars }) + axes(), 'Centres of the columns, ends of the error bars and of the trendline.'],
  ['second category axis reversed', single([20, 25, 20, 40, 35]) + one(S) + axes({ orient: 'maxMin' }), 'Order of the second columns and side of the second value axis.'],
];
const file = 'chart-2332-columns2.pptx';
const list = C.map(([label, plot, question, legend], i) => ({ id: `columns2-${String(i + 1).padStart(2, '0')}`, label, question, xml: chart(plot, { legend }) }));
const bytes = zipStored(deck('Column groups on two category axes', list));
checkPackage(bytes);
writeFileSync(new URL(file, import.meta.url), bytes);
const index = list.map(({ id, label, question }, i) => ({ id, file, slide: Math.floor(i / 12) + 1, row: Math.floor(i % 12 / 4) + 1, column: i % 4 * 3 + 1, parameter: label, question }));
writeFileSync(new URL('cases-columns2.json', import.meta.url), `${JSON.stringify(index, null, 2)}\n`);
console.log(index.length, 'charts');
