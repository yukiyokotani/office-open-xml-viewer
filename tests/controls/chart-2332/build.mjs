// Builds the issue 2332 chart controls next to this file:
//   node tests/controls/chart-2332/build.mjs
// writes chart-2332-<deck>.pptx and cases.json (one entry per chart).
import { writeFileSync } from 'node:fs';
import { zipStored } from '../../corpus/lib/zip.mjs';
import { checkPackage } from '../../corpus/lib/package-check.mjs';
import { CHARTEX_CT, CHARTEX_NS, CHARTEX_REL, CHART_COLORS_CT, CHART_STYLE_CT, axes, chartExPart, chartExStyleParts, dim, seriesText, uniqueId } from '../../corpus/lib/chartex.mjs';
import { BLUE, CATS, GREEN, ORANGE, RED, axis, catVal, chart, deck, grad, group, ln, num, patt, richTitle, secondary, ser, solid, sp, v } from './lib.mjs';

const decks = [];
const add = (name, title, box, cases) => decks.push({ name, title, box, cases: cases.map((c, i) => ({ id: `${name}-${String(i + 1).padStart(2, '0')}`, ...c })) });

// ── combo: draw order and layout of mixed chart families ──
{
  const A = (i, vals = [70, 60, 80, 50, 60], ax = [1, 2], o = {}) => group.area([ser('area', i, { vals, color: GREEN })], ax, o);
  const B = (i, vals = [40, 90, 30, 70, 90], ax = [1, 2], o = {}) => group.bar([ser('bar', i, { vals, color: BLUE })], ax, o);
  const L = (i, vals = [60, 40, 60, 40, 60], ax = [1, 2], color = ORANGE) => group.line([ser('line', i, { vals, color, w: 57150 })], ax);
  const big = { max: 100, min: 0 };
  const P = catVal({}, big), S = secondary({}, big);
  const XY = [1, 2, 3, 4, 5];
  const pt = { marker: `<c:marker><c:symbol val="circle"/><c:size val="12"/>${sp(solid(RED))}</c:marker>` };
  const X = (i, ax) => group.scatter([ser('scatter', i, { xs: XY, vals: [50, 50, 50, 50, 50], ...pt })], ax);
  const ohlc = [[20, 30, 25, 40, 35], [60, 70, 65, 80, 75], [10, 20, 15, 30, 25], [50, 25, 55, 35, 60]];
  const ST = (first, ax, n = 4) => group.stock((n === 4 ? ohlc : ohlc.slice(1)).map((vals, i) => ser('stock', first + i, { vals })), ax, { extra: `<c:hiLowLines/>${n === 4 ? '<c:upDownBars><c:gapWidth val="150"/><c:upBars/><c:downBars/></c:upDownBars>' : ''}` });
  const q = 'Which family is drawn on top, and does Office keep the chart as authored?';
  const c = (label, plot, question = q) => ({ label, question, xml: chart(plot, { legend: true }) });
  add('combo', 'Mixed chart families', 'Combination charts and secondary axes', [
    c('area, bar, line; all primary', A(0) + B(1) + L(2) + P),
    c('line, bar, area; all primary', L(0) + B(1) + A(2) + P),
    c('bar, area, line; line secondary', B(0) + A(1) + L(2, undefined, [3, 4]) + P + S),
    c('area, bar; area secondary', A(0, undefined, [3, 4]) + B(1) + P + S, 'Does a secondary area cover primary columns?'),
    c('line, area; both primary', L(0) + A(1) + P),
    c('bar secondary, line primary', B(0, undefined, [3, 4]) + L(1) + P + S, 'Do secondary columns cover a primary line?'),
    c('bar, line primary, line secondary', B(0) + L(1) + L(2, [30, 70, 30, 70, 30], [3, 4], GREEN) + P + S),
    c('bar prim, bar sec, line prim, line sec', B(0) + group.bar([ser('bar', 1, { vals: [20, 45, 15, 35, 45], color: GREEN })], [3, 4]) + L(2) + L(3, [30, 70, 30, 70, 30], [3, 4], RED) + P + S),
    c('column primary, scatter secondary', B(0) + X(1, [3, 4]) + P + axis('valAx', 4, 3, 'r', { crosses: 'max', ...big }) + axis('valAx', 3, 4, 't', { crosses: 'max', max: 6, min: 0 }), 'Which x scale places the points, and is the x axis shown?'),
    c('column, scatter on the same primary axes', B(0) + X(1, [1, 2]) + P, 'Does a scatter group accept a category axis, with x = category number?'),
    c('line, scatter on the same primary axes', L(0) + X(1, [1, 2]) + P, 'Same as 10 with a line group.'),
    c('area, scatter on the same primary axes', A(0) + X(1, [1, 2]) + P, 'Same as 10 with an area group.'),
    c('volume bar primary, high-low-close secondary', B(0, [30, 20, 40, 30, 20]) + ST(1, [3, 4], 3) + P + S, 'Volume-High-Low-Close: order, axis placement, line style.'),
    c('volume bar primary, open-high-low-close sec.', B(0, [30, 20, 40, 30, 20]) + ST(1, [3, 4], 4) + P + S, 'Volume-Open-High-Low-Close: automatic up/down bars.'),
    c('bar, stock (HLC), line; all primary', B(0, [30, 20, 40, 30, 20]) + ST(1, [1, 2], 3) + L(4) + P),
    c('stacked area, stacked line, primary', group.area([ser('area', 0, { vals: [20, 30, 20, 30, 20], color: GREEN }), ser('area', 1, { vals: [20, 20, 20, 20, 20], color: BLUE })], [1, 2], { grouping: 'stacked' }) + group.line([ser('line', 2, { vals: [10, 20, 10, 20, 10], color: ORANGE }), ser('line', 3, { vals: [30, 30, 30, 30, 30], color: RED })], [1, 2], { grouping: 'stacked' }) + P, 'Do the two families stack on each other or separately?'),
    c('stacked column + line + line, primary', group.bar([ser('bar', 0, { vals: [20, 30, 20, 30, 20], color: BLUE }), ser('bar', 1, { vals: [20, 20, 20, 20, 20], color: GREEN })], [1, 2], { grouping: 'stacked' }) + L(2) + L(3, [30, 70, 30, 70, 30], [1, 2], RED) + P, 'Two line groups on one axis pair.'),
    c('horizontal bar + line, both primary', B(0, undefined, [1, 2], { dir: 'bar' }) + L(1) + axis('catAx', 1, 2, 'l') + axis('valAx', 2, 1, 'b', big), 'Is the line drawn, and along which axis?'),
    c('column + bubble on the same axes', B(0) + group.bubble([ser('bubble', 1, { xs: XY, vals: [50, 50, 50, 50, 50], sizes: [1, 2, 3, 2, 1], color: RED })], [1, 2]) + P, 'Does Office accept a bubble group in a combination?'),
    c('column + pie', B(0) + '<c:pieChart><c:varyColors val="1"/>' + ser('pie', 1, { vals: [1, 2, 3, 2, 1], color: null }) + '<c:firstSliceAng val="0"/></c:pieChart>' + P, 'Position and size of a pie over a cartesian plot.'),
    c('visible secondary category axis, area line', A(0) + L(1, undefined, [3, 4]) + P + axis('valAx', 4, 3, 'r', { crosses: 'max', ...big }) + axis('catAx', 3, 4, 't', { crosses: 'max' }), 'Where do the secondary categories and the line go?'),
  ]);
}

// ── combo2: grouping, axis sides and category mapping of area, column, line ──
{
  const G = (kind, grouping, ax, first, rows, colors, extra = {}) => group[kind](rows.map((vals, i) => ser(kind, first + i, { vals, color: colors[i], w: 57150, ...extra })), ax, { grouping });
  const big = { max: 100, min: 0 };
  const P = catVal({}, big), S = secondary({}, big);
  const low = [20, 30, 20, 30, 20], flat = [20, 20, 20, 20, 20], up = [70, 60, 80, 50, 60], zig = [40, 90, 30, 70, 90], line = [60, 40, 60, 40, 60], line2 = [30, 70, 30, 70, 30];
  const A = (i, ax = [1, 2], vals = up, color = GREEN) => G('area', 'standard', ax, i, [vals], [color]);
  const B = (i, ax = [1, 2], vals = zig, color = BLUE, extra = {}) => G('bar', 'clustered', ax, i, [vals], [color], extra);
  const L = (i, ax = [1, 2], vals = line, color = ORANGE, extra = {}) => G('line', 'standard', ax, i, [vals], [color], extra);
  const c = (label, plot, question) => ({ label, question, xml: chart(plot, { legend: true }) });
  const order = 'In which order are the groups drawn?';
  add('combo2', 'Area, column and line combinations', 'Combination charts and secondary axes', [
    c('secondary area first, primary area, column', A(0, [3, 4], [90, 40, 90, 40, 90], ORANGE) + A(1) + B(2, [1, 2], [20, 30, 20, 30, 20]) + S + P, order),
    c('secondary line first, primary line, column', L(0, [3, 4], line2, RED) + L(1) + B(2) + S + P, order),
    c('secondary column first, primary column, area', B(0, [3, 4], [20, 45, 15, 35, 45], ORANGE) + B(1) + A(2) + S + P, order),
    c('stacked area, stacked column, stacked line', G('area', 'stacked', [1, 2], 0, [low, flat], [GREEN, RED]) + G('bar', 'stacked', [1, 2], 2, [flat, [10, 15, 10, 15, 10]], [BLUE, ORANGE]) + G('line', 'stacked', [1, 2], 4, [line, flat], ['000000', '9467BD']) + P, 'Does each group stack by itself?'),
    c('percent area, column, line secondary', G('area', 'percentStacked', [1, 2], 0, [low, up], [GREEN, RED]) + G('bar', 'percentStacked', [1, 2], 2, [zig, flat], [BLUE, ORANGE]) + L(4, [3, 4], line, '000000') + catVal({}, {}) + S, 'What does the primary axis show?'),
    c('area, column, line; crossBetween midCat', A(0) + B(1) + L(2) + catVal({}, { ...big, between: 'midCat' }), 'Are the outer columns cut, or is there half a category at the ends?'),
    c('column between, area midCat secondary', B(0) + A(1, [3, 4]) + P + secondary({}, { ...big, between: 'midCat' }), 'Does the area reach the plot edges while the columns keep their bands?'),
    c('reversed categories; area, column, line', A(0) + B(1) + L(2) + catVal({ orient: 'maxMin' }, big), 'Do all groups reverse? Side of the value axis?'),
    c('column, area sec., visible sec. categories', B(0) + A(1, [3, 4]) + P + axis('valAx', 4, 3, 'r', { crosses: 'max', ...big }) + axis('catAx', 3, 4, 't', { crosses: 'max' }), 'Where are the secondary categories?'),
    c('area 5, column 5, line 3 points', A(0) + B(1) + L(2, [1, 2], [60, 40, 60], ORANGE, { cats: ['A', 'B', 'C'] }) + P, 'Do three points sit on the first three of five categories?'),
    c('negative values; area, column, line', A(0, [1, 2], [50, -30, 60, -40, 20]) + B(1, [1, 2], [-40, 60, -20, 50, -60]) + L(2, [1, 2], [20, -50, 30, 10, -20]) + catVal({ lbl: 'low' }, {}), 'Automatic scale and fill base of the area.'),
    c('date axis; area, column, line', (() => { const dates = [45292, 45293, 45295, 45296, 45299]; const o = { dates }; return G('area', 'standard', [1, 2], 0, [up], [GREEN], o) + G('bar', 'clustered', [1, 2], 1, [zig], [BLUE], o) + G('line', 'standard', [1, 2], 2, [line], [ORANGE], o); })() + axis('dateAx', 1, 2, 'b', { code: 'd', base: 'days', major: 1, majorTime: 'days' }) + axis('valAx', 2, 1, 'l', big), 'Widths and positions on a date axis.'),
  ]);

  // ── combo3: legend order with two families, negative and blank values of stacked areas ──
  const legend = 'In which order does the legend list the series?';
  const stacked = (sets, o) => G('area', 'stacked', [1, 2], 0, sets, [GREEN, RED], o);
  // Drops the third point of the first series; c:dispBlanksAs is gap.
  const blank = (xml) => xml.replace(/(<c:val>.*?)<c:pt idx="2">.*?<\/c:pt>/s, '$1');
  add('combo3', 'Legend order and stacked areas beside columns', 'Combination charts and secondary axes', [
    c('column, area secondary', B(0) + A(1, [3, 4]) + S + P, legend),
    c('line, column secondary', L(0) + B(1, [3, 4]) + S + P, legend),
    c('line, area secondary', L(0) + A(1, [3, 4]) + S + P, legend),
    c('line, column, area; same axes', L(0) + B(1) + A(2) + P, legend),
    c('stacked area with negatives, column', stacked([[40, -20, 30, -10, 20], [20, 30, -20, -30, 20]]) + B(2, [1, 2], flat) + catVal({ lbl: 'low' }, {}), 'Do negative areas stack apart from the positive ones?'),
    c('stacked area with one blank, column', blank(stacked([[40, 30, 35, 30, 40], flat])) + B(2, [1, 2], [10, 10, 10, 10, 10]) + P, 'Is there a gap, or does the blank count as zero?'),
    c('column, area; crossBetween midCat', B(0) + A(1) + catVal({}, { ...big, between: 'midCat' }), 'Are the outer columns cut, or is there half a category at the ends?'),
  ]);
}

// ── dates: automatic units of a date axis ──
{
  const serial = (y, m, d) => Date.UTC(y, m - 1, d) / 864e5 + 25569;
  const daily = (n, start = serial(2023, 1, 1), step = 1) => Array.from({ length: n }, (_, i) => start + i * step);
  const monthly = (n, y = 2020, m = 1, step = 1) => Array.from({ length: n }, (_, i) => serial(y, m + i * step, 1));
  const vals = (n) => Array.from({ length: n }, (_, i) => 20 + (i % 5) * 10);
  const c = (label, dates, o = {}, question = 'Which major unit and first label does Office choose?') => ({
    label, question, w: o.w, rowKey: o.w === 6 ? 'wide' : '',
    xml: chart((o.bar ? group.bar([ser('bar', 0, { vals: vals(dates.length), dates })], [1, 2]) : group.line([ser('line', 0, { vals: vals(dates.length), dates })], [1, 2]))
      + axis('dateAx', 1, 2, 'b', { code: o.code ?? 'yyyy\\-mm\\-dd', ...o.axis }) + axis('valAx', 2, 1, 'l', { max: 80, min: 0, between: o.between }), { sz: o.sz }),
  });
  const D = { axis: { base: 'days' } };
  add('dates', 'Date axis, automatic units', 'Date axes', [
    ...[5, 10, 14, 20, 31, 45, 60, 90, 120, 180, 270, 365, 730, 1461].map((n) => c(`${n} days, base days, no major unit`, daily(n), D)),
    ...[6, 12, 18, 24, 36, 60, 120].map((n) => c(`${n} months, base months, no major unit`, monthly(n), { axis: { base: 'months' }, code: 'mmm\\-yy' })),
    ...[5, 12, 30].map((n) => c(`${n} years, base years, no major unit`, Array.from({ length: n }, (_, i) => serial(1990 + i, 1, 1)), { axis: { base: 'years' }, code: 'yyyy' })),
    c('60 days, short label d', daily(60), { ...D, code: 'd' }, 'Does the label width change the interval?'),
    c('60 days, 14 pt labels', daily(60), { ...D, sz: 1400 }, 'Does the font size change the interval?'),
    c('60 days, column chart', daily(60), { ...D, bar: true }, 'Does the family change the interval?'),
    c('60 days, midCat', daily(60), { ...D, between: 'midCat' }, 'Does crossBetween change the interval?'),
    c('60 days, wide', daily(60), { ...D, w: 6 }, 'Does the plot width change the interval?'),
    c('365 days, wide', daily(365), { ...D, w: 6 }, 'Does the plot width change the interval?'),
    c('no base unit: 12 month starts', monthly(12), {}, 'Which base unit is derived for monthly data?'),
    c('no base unit: 12 quarters', monthly(12, 2020, 1, 3), {}, 'Which base unit is derived for quarterly data?'),
    c('no base unit: 6 years', monthly(6, 2015, 1, 12), {}, 'Which base unit is derived for yearly data?'),
    c('no base unit: 20 weeks', daily(20, undefined, 7), {}, 'Which base unit is derived for weekly data?'),
    c('no base unit: 12 month ends', Array.from({ length: 12 }, (_, i) => serial(2020, i + 2, 0)), {}, 'Which base unit is derived for month ends?'),
    c('no base unit: 60 days', daily(60), {}, 'Same as 07 without the base unit.'),
    c('starts mid-month: 90 days from 17 Jan', daily(90, serial(2023, 1, 17)), D, 'Do automatic ticks start at the first date or a calendar boundary?'),
    c('365 days, base days, majorTimeUnit months only', daily(365), { axis: { base: 'days', majorTime: 'months' } }, 'Which count goes with an authored unit without a number?'),
    c('60 days, majorUnit 7 without a time unit', daily(60), { axis: { base: 'days', major: 7 } }, 'Which time unit goes with an authored number?'),
    c('60 days, minor ticks, no units', daily(60), { axis: { base: 'days', minorTick: 'out' } }, 'Which automatic minor unit is drawn?'),
  ]);
  const frac = (label, dates, axisO, code) => c(label, dates, { axis: { base: 'months', ...axisO }, code }, 'How does Office step a fractional calendar unit?');
  add('dateunits', 'Date axis, fractional units', 'Date axes', [
    ...[0.5, 1.4, 1.5, 1.6, 2.5, 3.5, 4.5, 6.5].map((u) => frac(`24 months, major ${u} months`, monthly(24), { major: u, majorTime: 'months' }, 'mmm\\-yy')),
    ...[0.5, 1.5, 2.5, 4.5].map((u) => frac(`12 years, major ${u} years`, monthly(12, 2010, 1, 12), { major: u, majorTime: 'years', base: 'years' }, 'yyyy')),
    ...[1.5, 2.5].map((u) => frac(`14 days, major ${u} days`, daily(14), { major: u, majorTime: 'days', base: 'days' }, 'mm\\-dd')),
  ]);
}

// ── crossing: numeric-X and other axis crossings ──
{
  const xy = (xs, vals) => group.scatter([ser('scatter', 0, { xs, vals })], [1, 2]);
  const bub = (xs, vals) => group.bubble([ser('bubble', 0, { xs, vals, sizes: [1, 1, 1] })], [1, 2]);
  const c = (label, plot, h = {}, w = {}, question = 'Where are both axis rules and their labels?') => ({ label, question, xml: chart(plot + axis('valAx', 1, 2, 'b', { between: 'midCat', ...h }) + axis('valAx', 2, 1, 'l', { between: 'midCat', ...w })) });
  const mixX = [-4, 2, 8], mixY = [-30, 10, 50];
  const neg = [-8, -5, -2], pos = [2, 5, 8];
  const F = { min: 0, max: 10 }, G = { min: 0, max: 60 };
  const line = (label, vals, cat = {}, val = {}, question = 'Where is the category axis and where are its labels?') => ({ label, question, xml: chart(group.line([ser('line', 0, { vals })], [1, 2]) + catVal(cat, val)) });
  const bar = (label, vals, cat = {}, val = {}, question = 'Where is the category axis and where are its labels?', dir = 'col') => ({ label, question, xml: chart(group.bar([ser('bar', 0, { vals })], [1, 2], { dir })
    + (dir === 'bar' ? axis('catAx', 1, 2, 'l', cat) + axis('valAx', 2, 1, 'b', val) : catVal(cat, val))) });
  add('crossing', 'Axis crossing', 'Axis crossing', [
    c('scatter, mixed signs, autoZero', xy(mixX, mixY)),
    c('scatter, all y negative, autoZero', xy(pos, neg)),
    c('scatter, all x negative, autoZero', xy(neg, pos)),
    c('scatter, y -60 to -10, autoZero', xy(pos, [-50, -30, -20]), {}, { min: -60, max: -10 }),
    c('scatter, y 10 to 60, autoZero', xy(pos, [20, 30, 50]), {}, { min: 10, max: 60 }),
    c('scatter, x axis crosses max', xy(pos, [20, 30, 50]), { ...F, crosses: 'max' }, G),
    c('scatter, y axis crosses max', xy(pos, [20, 30, 50]), F, { ...G, crosses: 'max' }),
    c('scatter, crossesAt y 30, x 4', xy(pos, [20, 30, 50]), { ...F, at: 30 }, { ...G, at: 4 }),
    c('scatter, crossesAt outside the range', xy(pos, [20, 30, 50]), { ...F, at: 100 }, { ...G, at: -5 }),
    c('scatter, y reversed, autoZero', xy(pos, [20, 30, 50]), F, { ...G, orient: 'maxMin' }),
    c('scatter, y reversed, x crosses max', xy(pos, [20, 30, 50]), { ...F, crosses: 'max' }, { ...G, orient: 'maxMin' }),
    c('scatter, y reversed, x crosses min', xy(pos, [20, 30, 50]), { ...F, crosses: 'min' }, { ...G, orient: 'maxMin' }),
    c('scatter, x reversed, y crosses max', xy(pos, [20, 30, 50]), { ...F, orient: 'maxMin' }, { ...G, crosses: 'max' }),
    c('scatter, both reversed, autoZero', xy(pos, [20, 30, 50]), { ...F, orient: 'maxMin' }, { ...G, orient: 'maxMin' }),
    c('scatter, log y, autoZero', xy(pos, [20, 300, 5000]), F, { log: 10 }),
    c('scatter, log y 0.01 to 100, autoZero', xy(pos, [0.02, 1, 50]), F, { log: 10 }),
    c('scatter, log y, crossesAt 100', xy(pos, [20, 300, 5000]), { ...F, at: 100 }, { log: 10 }),
    c('scatter, tick labels low, mixed signs', xy(mixX, mixY), { lbl: 'low' }, { lbl: 'low' }),
    c('scatter, tick labels high, mixed signs', xy(mixX, mixY), { lbl: 'high' }, { lbl: 'high' }),
    c('scatter, crossBetween between', xy(pos, [20, 30, 50]), { ...F, between: 'between' }, { ...G, between: 'between' }, 'Does crossBetween inset a numeric x axis?'),
    c('bubble, mixed signs, autoZero', bub(mixX, mixY)),
    c('bubble, all y negative, autoZero', bub(pos, neg)),
    line('line, log 0.01 to 100, autoZero', [0.02, 0.5, 3, 20, 50], {}, { log: 10 }),
    line('line, log, crossesAt 1', [0.02, 0.5, 3, 20, 50], { at: 1 }, { log: 10 }),
    line('line, y reversed, crosses max', [20, 30, 50, 40, 30], { crosses: 'max' }, { orient: 'maxMin' }),
    line('line, value axis crosses at category 3', [20, 30, 50, 40, 30], {}, { at: 3 }),
    line('line, value axis at category 3, midCat', [20, 30, 50, 40, 30], {}, { at: 3, between: 'midCat' }),
    line('line, value axis at category 3, reversed', [20, 30, 50, 40, 30], { orient: 'maxMin' }, { at: 3 }),
    line('line, crossBetween omitted', [20, 30, 50, 40, 30], {}, { between: null }, 'Which crossBetween does Office assume for a line chart?'),
    line('line, all negative, autoZero', [-20, -30, -50, -40, -30]),
    bar('column, all negative, autoZero', [-20, -30, -50, -40, -30]),
    bar('column, category axis crosses max', [20, 30, 50, 40, 30], { crosses: 'max' }),
    bar('column, categories reversed', [20, 30, 50, 40, 30], { orient: 'maxMin' }, {}, 'On which side are the value axis and its labels?'),
    bar('column, value axis crosses max', [20, 30, 50, 40, 30], {}, { crosses: 'max' }, 'On which side are the value axis and its labels?'),
    bar('column, value axis crosses at category 3', [20, 30, 50, 40, 30], {}, { at: 3 }, 'Where is the value axis and where are its labels?'),
    bar('bar, categories reversed', [20, 30, 50, 40, 30], { orient: 'maxMin' }, {}, 'Is the value axis at the top?', 'bar'),
    bar('bar, categories reversed, value axis crosses max', [20, 30, 50, 40, 30], { orient: 'maxMin' }, { crosses: 'max' }, 'Is the value axis at the bottom?', 'bar'),
    c('scatter, all y negative, x tick labels low', xy(pos, neg), { lbl: 'low' }),
    c('scatter, y reversed, x tick labels low', xy(pos, [20, 30, 50]), { ...F, lbl: 'low' }, { ...G, orient: 'maxMin' }),
    c('scatter, y reversed, x tick labels high', xy(pos, [20, 30, 50]), { ...F, lbl: 'high' }, { ...G, orient: 'maxMin' }),
  ]);
}

// ── decor: automatic paint of line decorations by chart style ──
{
  const lines = (extra, n = 2) => group.line([ser('line', 0, { vals: [20, 60, 30, 70, 40] }), ser('line', 1, { vals: [60, 30, 70, 40, 60] }), ser('line', 2, { vals: [40, 45, 50, 45, 40] })].slice(0, n), [1, 2], { extra });
  const UD = '<c:upDownBars><c:gapWidth val="150"/><c:upBars/><c:downBars/></c:upDownBars>';
  const OHLC = [[20, 50, 25, 60, 35], [60, 70, 65, 80, 75], [10, 20, 15, 30, 25], [50, 25, 55, 35, 60]];
  const stock = (extra) => group.stock(OHLC.map((vals, i) => ser('stock', i, { vals })), [1, 2], { extra });
  const c = (label, plot, style, question) => ({ label, question, xml: chart(plot + catVal({}, { max: 100, min: 0 }), { style }) });
  const STYLES = [undefined, 1, 2, 3, 8, 9, 10, 11, 17, 18, 25, 26, 33, 34, 41, 42, 48];
  add('decor', 'Automatic paint of line decorations', 'lineChart/upDownBars; Stock drop lines, high-low lines and up/down bars', [
    ...STYLES.map((s) => c(`line, up/down bars, style ${s ?? 'omitted'}`, lines(UD), s, 'Fill and outline of empty upBars / downBars.')),
    ...STYLES.map((s) => c(`stock OHLC, style ${s ?? 'omitted'}`, stock(`<c:hiLowLines/>${UD}`), s, 'Fill and outline of bars, colour and width of the high-low line.')),
    ...[undefined, 2, 3, 10, 34, 42].map((s) => c(`line, drop lines + high-low lines, style ${s ?? 'omitted'}`, lines('<c:dropLines/><c:hiLowLines/>', 3), s, 'Colour and width of empty dropLines / hiLowLines.')),
    c('line, up/down bars, gap 0', lines(UD.replace('150', '0')), 2, 'Bar width at gapWidth 0.'),
    c('line, up/down bars, gap 500', lines(UD.replace('150', '500')), 2, 'Bar width at gapWidth 500.'),
    c('two line groups, each with drop lines', group.line([ser('line', 0, { vals: [20, 60, 30, 70, 40] })], [1, 2], { extra: '<c:dropLines/>' }) + group.line([ser('line', 1, { vals: [60, 30, 70, 40, 60] })], [3, 4], { extra: `<c:dropLines>${sp(ln(19050, RED))}</c:dropLines>` }) + secondary({}, { max: 100, min: 0 }), 2, 'Two line groups: is every group property kept?'),
    c('two line groups, standard + percent stacked', group.line([ser('line', 0, { vals: [20, 60, 30, 70, 40] })], [1, 2]) + group.line([ser('line', 1, { vals: [60, 30, 70, 40, 60] }), ser('line', 2, { vals: [40, 45, 50, 45, 40] })], [3, 4], { grouping: 'percentStacked' }) + secondary({}, { max: 1, min: 0, code: '0%' }), 2, 'Two line groups with different grouping.'),
  ]);
}

// ── errbars: caps and widths ──
{
  const eb = (w, cap, o = {}) => `<c:errBars>${o.dir ? v('errDir', o.dir) : ''}<c:errBarType val="both"/><c:errValType val="fixedVal"/>${v('noEndCap', cap)}<c:val val="${o.val ?? 15}"/>${w === null ? '' : sp(ln(w, '000000', o.inner))}</c:errBars>`;
  const Y = [50, 40, 60, 50, 40], X = [1, 2, 3, 4, 5];
  const c = (label, plot, axes, question = 'Length and stroke of the end cap.') => ({ label, question, xml: chart(plot + axes) });
  const VAL = catVal({}, { max: 100, min: 0 });
  const XYAX = axis('valAx', 1, 2, 'b', { min: 0, max: 6, between: 'midCat' }) + axis('valAx', 2, 1, 'l', { min: 0, max: 100, between: 'midCat' });
  add('errbars', 'Error bars', 'errorBar role', [
    c('line, automatic error bar line', group.line([ser('line', 0, { vals: Y, errBars: eb(null, 0, { dir: 'y' }) })], [1, 2]), VAL),
    ...[3175, 6350, 9525, 19050, 38100, 76200, 127000].map((w) => c(`line, error bar line ${w / 12700} pt`, group.line([ser('line', 0, { vals: Y, errBars: eb(w, 0, { dir: 'y' }) })], [1, 2]), VAL)),
    c('column, error bar line 0.75 pt', group.bar([ser('bar', 0, { vals: Y, errBars: eb(9525, 0) })], [1, 2]), VAL),
    c('column, narrow bars, 0.75 pt', group.bar([ser('bar', 0, { vals: Y, errBars: eb(9525, 0) })], [1, 2], { gap: 500 }), VAL, 'Does the bar width change the cap?'),
    c('area, error bar line 0.75 pt', group.area([ser('area', 0, { vals: Y, errBars: eb(9525, 0, { dir: 'y' }) })], [1, 2]), VAL),
    c('scatter, x and y error bars, 0.75 pt', group.scatter([ser('scatter', 0, { xs: X, vals: Y, errBars: eb(9525, 0, { dir: 'x', val: 0.3 }) + eb(9525, 0, { dir: 'y' }) })], [1, 2]), XYAX),
    c('scatter, y error bars 6 pt, marker 6', group.scatter([ser('scatter', 0, { xs: X, vals: Y, errBars: eb(76200, 0, { dir: 'y' }) })], [1, 2]), XYAX, 'Cap against the marker for a thick bar.'),
    c('line, no end cap', group.line([ser('line', 0, { vals: Y, errBars: eb(9525, 1, { dir: 'y' }) })], [1, 2]), VAL, 'Bar without cap (counterexample).'),
    c('line, dashed 1.5 pt', group.line([ser('line', 0, { vals: Y, errBars: eb(19050, 0, { dir: 'y', inner: '<a:prstDash val="dash"/>' }) })], [1, 2]), VAL, 'Is the cap dashed too?'),
  ]);
}

// ── strokes: structured outlines on axes, gridlines and decorations ──
{
  const G = (inner, w = 38100) => sp(`<a:ln w="${w}">${inner}</a:ln>`);
  const PAINT = [
    ['gradient 0', grad(0)], ['gradient 90', grad(5400000)], ['pattern', patt],
    ['custom dash 6-3', `${solid('000000')}<a:custDash><a:ds d="600000" sp="300000"/></a:custDash>`],
  ];
  const cmpd = (w) => sp(`<a:ln w="${w}" cmpd="dbl">${solid('000000')}</a:ln>`);
  const shadow = sp(`<a:ln w="19050">${solid('000000')}</a:ln><a:effectLst><a:outerShdw blurRad="25400" dist="50800" dir="2700000" algn="tl"><a:srgbClr val="FF0000"/></a:outerShdw></a:effectLst>`);
  const L = (o = {}, extra = '') => group.line([ser('line', 0, { vals: [20, 60, 30, 70, 40], w: 9525, ...o })], [1, 2], { extra });
  const C = (cat = {}, val = {}) => catVal(cat, { max: 100, min: 0, ...val });
  const targets = [
    ['category axis', (s) => L() + C({ spPr: s })],
    ['value axis', (s) => L() + C({}, { spPr: s })],
    ['value gridlines', (s) => L() + C({}, { grid: `<c:majorGridlines>${s}</c:majorGridlines>` })],
    ['category gridlines', (s) => L() + C({ grid: `<c:majorGridlines>${s}</c:majorGridlines>` })],
    ['drop lines', (s) => L({}, `<c:dropLines>${s}</c:dropLines>`) + C()],
    ['high-low lines', (s) => group.line([ser('line', 0, { vals: [20, 60, 30, 70, 40], w: 9525 }), ser('line', 1, { vals: [60, 30, 70, 40, 90], w: 9525 })], [1, 2], { extra: `<c:hiLowLines>${s}</c:hiLowLines>` }) + C()],
    ['trendline', (s) => L({ trendline: `<c:trendline>${s}<c:trendlineType val="linear"/><c:dispRSqr val="0"/><c:dispEq val="0"/></c:trendline>` }) + C()],
    ['error bars', (s) => L({ errBars: `<c:errBars><c:errDir val="y"/><c:errBarType val="both"/><c:errValType val="fixedVal"/><c:noEndCap val="0"/><c:val val="15"/>${s}</c:errBars>` }) + C()],
    ['series lines', (s) => group.bar([ser('bar', 0, { vals: [20, 60, 30, 70, 40] })], [1, 2], { grouping: 'stacked', serLines: `<c:serLines>${s}</c:serLines>` }) + C()],
    ['data table', (s) => `${L()}${C()}<c:dTable><c:showHorzBorder val="1"/><c:showVertBorder val="1"/><c:showOutline val="1"/><c:showKeys val="1"/>${s}</c:dTable>`],
  ];
  const c = (label, xml, question) => ({ label, question, xml: chart(xml) });
  add('strokes', 'Structured outlines', 'Axis roles; Decoration lines; Linked-role effects', targets.flatMap(([name, make]) => [
    ...PAINT.map(([p, inner]) => c(`${name}, ${p}`, make(G(inner)), 'Extent the gradient or pattern is mapped to; dash phase.')),
    c(`${name}, double 6 pt`, make(cmpd(76200)), 'Is the compound outline drawn as two rails?'),
    c(`${name}, outer shadow`, make(shadow), 'Is the effect drawn on this element?'),
  ]));
}

// ── ofpie: gap, size and connector geometry ──
{
  const S = ser('pie', 0, { vals: [40, 25, 15, 8, 7, 5], cats: ['A', 'B', 'C', 'D', 'E', 'F'], color: null });
  const c = (label, o, question = 'Both plot rectangles, the gap between them and the connector end points.') => ({ label, question, xml: chart(group.ofPie(S, { split: 'pos', pos: 3, gap: 100, size: 75, ...o })) });
  const both = ['pie', 'bar'];
  add('ofpie', 'Pie of pie and bar of pie', 'Pie-of-pie / bar-of-pie', [
    ...both.flatMap((type) => [0, 50, 100, 200, 500].map((gap) => c(`${type}, gap ${gap}, second size 75`, { type, gap }))),
    ...both.flatMap((type) => [5, 50, 100, 200].map((size) => c(`${type}, gap 100, second size ${size}`, { type, size }))),
    ...both.map((type) => c(`${type}, series lines omitted`, { type, serLines: '' }, 'Are connectors drawn without c:serLines?')),
    ...both.map((type) => c(`${type}, series lines 3 pt red`, { type, serLines: `<c:serLines>${sp(ln(38100, 'FF0000'))}</c:serLines>` }, 'Connector end points with a visible width.')),
    ...both.map((type) => c(`${type}, one secondary point`, { type, pos: 1 }, 'Geometry with a single secondary point.')),
    ...both.map((type) => c(`${type}, gap and size omitted`, { type, gap: null, size: null }, 'Application defaults.')),
  ]);
}

// ── titles: shape properties of chart text ──
{
  const FILL = solid('FFF2CC'), LINE = ln(12700, 'FF0000');
  const box = sp(FILL + LINE);
  const INS = '<a:bodyPr lIns="91440" tIns="91440" rIns="91440" bIns="91440"/>';
  const plot = (cat = {}, val = {}) => group.line([ser('line', 0, { vals: [20, 60, 30, 70, 40] })], [1, 2]) + catVal(cat, { max: 100, min: 0, ...val });
  const c = (label, xml, question = 'Rectangle of the frame around the text, and what moves because of it.') => ({ label, question, xml });
  const SH = sp(`${FILL}${LINE}<a:effectLst><a:outerShdw blurRad="25400" dist="50800" dir="2700000" algn="tl"><a:srgbClr val="808080"/></a:outerShdw></a:effectLst>`);
  add('titles', 'Title frames', 'Chart text and title / axisTitle shape components', [
    c('title, no frame', chart(plot(), { title: richTitle('Title gypA') })),
    c('title, fill and outline', chart(plot(), { title: richTitle('Title gypA', box) })),
    c('title, fill and outline, 18 pt', chart(plot(), { title: richTitle('Title gypA', box, '<a:bodyPr/>', 1800) }), 'Do the insets scale with the font?'),
    c('title, fill and outline, 7.2 pt insets', chart(plot(), { title: richTitle('Title gypA', box, INS) }), 'Are authored insets used?'),
    c('title, outline 6 pt', chart(plot(), { title: richTitle('Title gypA', sp(ln(76200, 'FF0000'))) }), 'Does the outline width change the frame?'),
    c('title, gradient fill', chart(plot(), { title: richTitle('Title gypA', sp(grad(0))) })),
    c('title, outer shadow', chart(plot(), { title: richTitle('Title gypA', SH) })),
    c('title, two lines, frame', chart(plot(), { title: richTitle('Title gypA', box).replace('</a:p></c:rich>', '</a:p><a:p><a:pPr><a:defRPr sz="900" b="0"/></a:pPr><a:r><a:rPr lang="en-US" sz="900" b="0"/><a:t>second</a:t></a:r></a:p></c:rich>') })),
    c('category axis title, frame', chart(plot({ title: richTitle('Axis gypA', box) }))),
    c('value axis title, frame, rotated', chart(plot({}, { title: richTitle('Axis gypA', box, '<a:bodyPr rot="-5400000" vert="horz"/>') }))),
  ]);
}

// ── crossing2: base line of areas, stacks and bars beside an axis that is not at zero ──
{
  const V = [20, 30, 50, 40, 30], M = [-20, 30, -10, 40, -30], N = [-20, -30, -50, -40, -30], W = [30, 20, 10, 20, 30];
  const q = 'To which value are the areas or bars filled, and where are both axes and their labels?';
  const c = (label, plot, cat = {}, val = {}, dir = 'col') => ({ label, question: q, xml: chart(plot + (dir === 'bar' ? axis('catAx', 1, 2, 'l', cat) + axis('valAx', 2, 1, 'b', val) : catVal(cat, val))) });
  const A = (sets, o) => group.area(sets.map((vals, i) => ser('area', i, { vals, color: [BLUE, ORANGE][i] })), [1, 2], o);
  const B = (sets, o) => group.bar(sets.map((vals, i) => ser('bar', i, { vals, color: [BLUE, ORANGE][i] })), [1, 2], o);
  const stacked = { grouping: 'stacked' };
  add('crossing2', 'Fill base of areas and bars', 'Axis crossing', [
    c('area, mixed signs, autoZero', A([M])),
    c('area, all negative, autoZero', A([N])),
    c('area, category axis crosses at 25', A([V]), { at: 25 }),
    c('area, category axis crosses max', A([V]), { crosses: 'max' }),
    c('area, mixed signs, category axis crosses min', A([M]), { crosses: 'min' }),
    c('stacked area, category axis crosses at 25', A([V, W], stacked), { at: 25 }),
    c('column, category axis crosses at 25', B([V]), { at: 25 }),
    c('stacked column, category axis crosses at 25', B([V, W], stacked), { at: 25 }),
    c('stacked column, category axis crosses max', B([V, W], stacked), { crosses: 'max' }),
    c('area, categories reversed', A([V]), { orient: 'maxMin' }),
    c('bar, value axis reversed', B([V], { dir: 'bar' }), {}, { orient: 'maxMin' }, 'bar'),
    c('bar, category axis crosses max', B([V], { dir: 'bar' }), { crosses: 'max' }, {}, 'bar'),
  ]);
}

// ── colors: linear Chart Colors methods on chart extensions ──
{
  const CX1 = 'http://schemas.microsoft.com/office/drawing/2015/9/8/chartex';
  const acc = (list) => list.map((i) => `<a:schemeClr val="accent${i}"/>`).join('');
  const side = (meth, list) => {
    const src = chartExStyleParts('x', 1).parts;
    const style = src['x/style1.xml'].replace(/<cs:dataPoint>.*?<\/cs:dataPoint>/, '<cs:dataPoint><cs:lnRef idx="0"/><cs:fillRef idx="0"><cs:styleClr val="auto"/></cs:fillRef><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef><cs:spPr><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></cs:spPr></cs:dataPoint>');
    const colors = src['x/colors1.xml'].replace('meth="cycle" id="10"', `meth="${meth}" id="${meth === 'cycle' ? 10 : 14}"`).replace(/<a:schemeClr.*(?=<cs:variation)/, acc(list));
    const base = 'http://schemas.microsoft.com/office/2011/relationships/';
    return { style: { xml: style, ct: CHART_STYLE_CT, rel: `${base}chartStyle` }, colors: { xml: colors, ct: CHART_COLORS_CT, rel: `${base}chartColorStyle` } };
  };
  let k = 0;
  // `other(names, k)` replaces the sunburst: { data, plot, ax, need }.
  const c = (label, meth, list, n, other) => {
    k += 1;
    const names = Array.from({ length: n }, (_, i) => `P${i + 1}`);
    const alt = other?.(names, k);
    const xml = alt ? chartExPart({ data: alt.data, titleText: `${meth} ${label.split(':')[0]}`, titlePt: 8, textPt: 7, plot: alt.plot, axesXml: axes(alt.ax ?? {}), legend: 'r' }) : chartExPart({
      data: [[0, dim('str', 'cat', { levels: [names, names] }) + dim('num', 'size', { levels: [names.map(() => 1)], formatCode: 'General' })]],
      titleText: `${meth} ${n}`, titlePt: 8, textPt: 7,
      plot: `<cx:series layoutId="sunburst" uniqueId="${uniqueId(k)}">${seriesText('Sheet1!$A$1', 'S')}<cx:dataId val="0"/></cx:series>`,
      axesXml: axes({}), legend: 'r',
    });
    const id = k;
    const need = alt?.need ?? CX1, prefix = need === CX1 ? 'cx1' : 'cx2';
    return {
      label, kind: 'chartex', xml, ct: CHARTEX_CT, rel: CHARTEX_REL, side: side(meth, list),
      question: 'Colour of every point: brightness endpoints and spacing of the linear method.',
      frame: (nn, f, rid) => `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:${prefix}="${need}" Requires="${prefix}"><p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${2000 + nn}" name="colors ${id}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${f.x}" y="${f.y}"/><a:ext cx="${f.cx}" cy="${f.cy}"/></p:xfrm><a:graphic><a:graphicData uri="${CHARTEX_NS}"><cx:chart xmlns:cx="${CHARTEX_NS}" r:id="${rid}"/></a:graphicData></a:graphic></p:graphicFrame></mc:Choice><mc:Fallback/></mc:AlternateContent>`,
    };
  };
  add('colors', 'Linear Chart Colors methods', 'Linear Chart Colors methods', [
    c('cycle, accents 1-3, 6 points', 'cycle', [1, 2, 3], 6),
    ...[2, 3, 4, 5, 6, 7].map((n) => c(`withinLinear, accent 1, ${n} points`, 'withinLinear', [1], n)),
    c('withinLinearReversed, accent 1, 6 points', 'withinLinearReversed', [1], 6),
    c('acrossLinear, accents 1-3, 6 points', 'acrossLinear', [1, 2, 3], 6),
    c('acrossLinearReversed, accents 1-3, 6 points', 'acrossLinearReversed', [1, 2, 3], 6),
    c('withinLinear, accent 2, 6 points', 'withinLinear', [2], 6),
    c('withinLinear, accent 4, 6 points', 'withinLinear', [4], 6),
  ]);

  // ── colors2: other point counts of acrossLinear, and other layouts ──
  const series = (layout, id, i, name, extra = '') => `<cx:series layoutId="${layout}" uniqueId="${uniqueId(id * 10 + i)}">${seriesText(`Sheet1!$${'BCDE'[i]}$1`, name)}<cx:dataId val="${i}"/>${extra}</cx:series>`;
  const rows = (names, vals) => dim('str', 'cat', { levels: [names] }) + dim('num', 'val', { levels: [vals], formatCode: 'General' });
  const value = { cat: {}, val: {} };
  const treemap = (names, id) => ({ data: [[0, dim('str', 'cat', { levels: [names, names] }) + dim('num', 'size', { levels: [names.map(() => 1)], formatCode: 'General' })]], plot: series('treemap', id, 0, 'S', '<cx:layoutPr><cx:parentLabelLayout val="none"/></cx:layoutPr>') });
  const waterfall = (names, id) => ({ data: [[0, rows(names, [40, 30, -20, -10, 40])]], ax: value, plot: series('waterfall', id, 0, 'S', '<cx:layoutPr><cx:subtotals><cx:idx val="4"/></cx:subtotals></cx:layoutPr>') });
  const funnel = (names, id) => ({ data: [[0, rows(names, [50, 40, 30, 20, 10])]], ax: { cat: {} }, need: 'http://schemas.microsoft.com/office/drawing/2015/10/21/chartex', plot: series('funnel', id, 0, 'S') });
  const box = (names, id) => ({
    data: names.map((_, i) => [i, dim('num', 'val', { levels: [[10, 20, 30, 40, 50].map((x) => x + 5 * i)], formatCode: 'General' })]), ax: value,
    plot: names.map((name, i) => series('boxWhisker', id, i, name, '<cx:layoutPr><cx:visibility meanLine="0" meanMarker="1" nonoutliers="0" outliers="1"/><cx:statistics quartileMethod="exclusive"/></cx:layoutPr>')).join(''),
  });
  add('colors2', 'Linear Chart Colors methods, more counts and layouts', 'Linear Chart Colors methods', [
    ...[2, 3, 4, 5, 7].map((n) => c(`acrossLinear, accents 1-3, ${n} points`, 'acrossLinear', [1, 2, 3], n)),
    ...[3, 4, 5].map((n) => c(`acrossLinear, accents 1-2, ${n} points`, 'acrossLinear', [1, 2], n)),
    c('treemap: 4 branches, accent 1', 'withinLinear', [1], 4, treemap),
    c('waterfall: increase, decrease, total, accent 1', 'withinLinear', [1], 5, waterfall),
    c('funnel: 5 points, accent 1', 'withinLinear', [1], 5, funnel),
    c('box and whisker: 4 series, accent 1', 'withinLinear', [1], 4, box),
  ]);

  // ── colors3: how many colours a waterfall takes ──
  const falls = (vals, totals) => (names, id) => ({ data: [[0, rows(names, vals)]], ax: value, plot: series('waterfall', id, 0, 'S', `<cx:layoutPr><cx:subtotals>${totals.map((i) => `<cx:idx val="${i}"/>`).join('')}</cx:subtotals></cx:layoutPr>`) });
  add('colors3', 'Colours of a waterfall', 'Linear Chart Colors methods', [
    c('waterfall: 3 points, 1 total', 'withinLinear', [1], 3, falls([40, -20, 20], [2])),
    c('waterfall: 8 points, 1 total', 'withinLinear', [1], 8, falls([40, 30, -20, -10, 20, -10, 10, 60], [7])),
    c('waterfall: 8 points, 3 totals', 'withinLinear', [1], 8, falls([40, 30, 70, -10, 20, 80, -10, 70], [2, 5, 7])),
    c('waterfall: 5 points, no total', 'withinLinear', [1], 5, falls([40, 30, -20, -10, 20], [])),
  ]);

  // ── colors4: one colour per series, or per format index? ──
  const columns = (names, id) => ({ data: names.map((_, i) => [i, rows(['A', 'B', 'C'], [30, 50, 40].map((x) => x - 10 * i))]), ax: value, plot: names.map((name, i) => series('clusteredColumn', id, i, name)).join('') });
  const pareto = (names, id) => ({
    data: [[0, rows(names, [50, 30, 15, 5])]], ax: { ...value, val2: { min: 0, max: 1, units: 'percentage' } },
    plot: `${series('clusteredColumn', id, 0, 'S', '<cx:layoutPr><cx:aggregation/></cx:layoutPr><cx:axisId val="1"/>')}<cx:series layoutId="paretoLine" ownerIdx="0" uniqueId="${uniqueId(id * 10 + 1)}"><cx:axisId val="2"/></cx:series>`,
  });
  const indexed = (names, id) => { const b = box(names, id); let i = 0; return { ...b, plot: b.plot.replace(/<cx:series /g, () => `<cx:series formatIdx="${[0, 3, 5][i++]}" `) }; };
  add('colors4', 'Colours of series', 'Linear Chart Colors methods', [
    c('column: 3 series', 'withinLinear', [1], 3, columns),
    c('pareto: column and line', 'withinLinear', [1], 4, pareto),
    c('box and whisker: format indexes 0, 3, 5', 'withinLinear', [1], 3, indexed),
  ]);
}

// ── labels: data labels of overlaid groups, horizontal bars with other groups, columns alone with midCat ──
{
  const dl = (tags = {}, pos) => `<c:dLbls>${v('dLblPos', pos)}${['LegendKey', 'Val', 'CatName', 'SerName', 'Percent', 'BubbleSize'].map((k) => v(`show${k}`, tags[k] ?? 0)).join('')}</c:dLbls>`;
  const val = dl({ Val: 1 }), big = { max: 100, min: 0 };
  const bars = [40, 90, 30, 70, 90], line = [60, 40, 60, 40, 60], up = [70, 60, 80, 50, 60];
  const S = (kind, i, vals, color, o = {}) => ser(kind, i, { vals, color, w: 38100, ...o });
  const B = (o, g = {}, ax = [1, 2]) => group.bar([S('bar', 0, bars, BLUE, o)], ax, g);
  const L = (o, ax = [1, 2], vals = line) => group.line([S('line', 1, vals, ORANGE, o)], ax);
  const P = catVal({}, big), c = (label, plot, question) => ({ label, question, xml: chart(plot, { legend: true }) });
  const where = 'Which labels are drawn, and where?', which = 'Along which axes does the second group run?';
  const flat = (cat = {}, value = big) => axis('catAx', 1, 2, 'l', cat) + axis('valAx', 2, 1, 'b', value);
  const H = { dir: 'bar' };
  add('labels', 'Labels of overlaid groups, horizontal bars', 'Combination charts and secondary axes', [
    c('column, line; both show values', B({ dLbls: val }) + L({ dLbls: val }) + P, where),
    c('column, line; only the line, position t', B() + L({ dLbls: dl({ Val: 1 }, 't') }) + P, where),
    c('column, line with markers 12', B() + L({ dLbls: val, marker: `<c:marker><c:symbol val="circle"/><c:size val="12"/>${sp(solid(RED))}</c:marker>` }) + P, 'Gap between marker and label.'),
    c('area, line; both show values', group.area([S('area', 0, up, GREEN, { dLbls: val })], [1, 2]) + L({ dLbls: val }) + P, where),
    c('stacked column, stacked line; values', group.bar([S('bar', 0, [20, 30, 20, 30, 20], BLUE, { dLbls: val }), S('bar', 1, [20, 20, 20, 20, 20], GREEN)], [1, 2], { grouping: 'stacked' }) + group.line([S('line', 2, [50, 60, 50, 60, 50], ORANGE), S('line', 3, [20, 20, 20, 20, 20], RED, { dLbls: val })], [1, 2], { grouping: 'stacked' }) + P, 'Own value or running total?'),
    c('horizontal bar, line; automatic scale', group.bar([S('bar', 0, [140, 290, 80, 170, 260], BLUE)], [1, 2], H) + L() + flat({}, {}), which),
    c('horizontal bar, line; reversed categories', B({}, H) + L() + flat({ orient: 'maxMin' }), which),
    c('horizontal bar, line; labels', B({ dLbls: val }, H) + L({ dLbls: val }) + flat(), where),
    c('horizontal bar, line on secondary axes', B({}, H) + L({}, [3, 4]) + flat() + secondary({}, big), which),
    c('horizontal bar, area', B({}, H) + group.area([S('area', 1, [20, 30, 20, 30, 20], GREEN)], [1, 2]) + flat(), which),
    c('column alone, midCat', B() + catVal({}, { ...big, between: 'midCat' }), 'Are the outer columns cut?'),
    c('column, line; midCat', B() + L() + catVal({}, { ...big, between: 'midCat' }), 'Are the outer columns cut?'),
  ]);

  // ── labels2: labels of areas without a line, labels beyond the axis range, authored bounds of a log axis ──
  const A = (o = {}, g = {}, vals = up) => group.area([S('area', 0, vals, GREEN, o)], [1, 2], g);
  const beyond = 'Is the label of B (below the minimum) drawn, and where?', bound = 'The other end of the axis when all values lie beyond the authored bound.';
  const low = [40, -20, 30, -5, 50], from0 = { min: 0, max: 60 };
  add('labels2', 'Labels of areas and labels beyond the axis', 'Combination charts and secondary axes', [
    c('area alone; values', A({ dLbls: val }) + P, where),
    c('stacked areas; both show values', group.area([S('area', 0, [40, 30, 40, 20, 30], GREEN, { dLbls: val }), S('area', 1, [30, 40, 20, 40, 30], BLUE, { dLbls: val })], [1, 2], { grouping: 'stacked' }) + P, where),
    c('area, column; the area shows values', A({ dLbls: val }) + group.bar([S('bar', 1, [30, 20, 30, 20, 30], BLUE)], [1, 2]) + P, where),
    c('stacked areas, line; the areas show values', group.area([S('area', 0, [40, 30, 40, 20, 30], GREEN, { dLbls: val }), S('area', 1, [30, 40, 20, 40, 30], BLUE, { dLbls: val })], [1, 2], { grouping: 'stacked' }) + group.line([S('line', 2, line, ORANGE)], [1, 2]) + P, where),
    c('column from -20 to 50, minimum 0', group.bar([S('bar', 0, low, BLUE, { dLbls: val })], [1, 2]) + catVal({}, from0), beyond),
    c('horizontal bar from -20 to 50, minimum 0', group.bar([S('bar', 0, low, BLUE, { dLbls: val })], [1, 2], H) + flat({}, from0), beyond),
    c('line, log axis, 2 to 9, minimum 10', group.line([S('line', 0, [2, 5, 9, 3, 8], BLUE)], [1, 2]) + catVal({}, { log: 10, min: 10 }), bound),
    c('column, log axis, 20 to 80, maximum 1', group.bar([S('bar', 0, [20, 50, 80, 30, 60], BLUE)], [1, 2]) + catVal({}, { log: 10, max: 1 }), bound),
  ]);

  // ── bounds: series that leave the authored range of the value axis ──
  const cut = 'What is drawn of the points above 80 and below 20 (lines, markers, labels, error bars)?', range2 = { max: 80, min: 20 };
  const out = [40, 95, 50, 5, 60], dot = `<c:marker><c:symbol val="circle"/><c:size val="9"/>${sp(solid(RED))}</c:marker>`;
  const whisker = `<c:errBars><c:errDir val="y"/><c:errBarType val="both"/><c:errValType val="fixedVal"/><c:noEndCap val="0"/><c:val val="25"/>${sp(ln(9525, '000000'))}</c:errBars>`;
  const O = (o = {}, vals = out) => group.line([S('line', 0, vals, ORANGE, o)], [1, 2]), Q = catVal({}, range2);
  add('bounds', 'Series beyond the axis bounds', 'Automatic value axis scale', [
    c('line', O() + Q, cut),
    c('line, markers', O({ marker: dot }) + Q, cut),
    c('line, markers, values', O({ marker: dot, dLbls: val }) + Q, cut),
    c('line, error bars 25', O({ errBars: whisker }, [40, 70, 50, 30, 60]) + Q, cut),
    c('smoothed line', O({ smooth: 1 }) + Q, cut),
    c('line at the bounds', O({ marker: dot }, [20, 80, 80, 20, 80]) + Q, 'Is half of the line and of the markers cut at the plot edge?'),
    c('column, line with markers', group.bar([S('bar', 1, [40, 50, 60, 50, 40], BLUE)], [1, 2]) + O({ marker: dot }) + Q, cut),
    c('area; values', group.area([S('area', 0, out, GREEN, { dLbls: val })], [1, 2]) + Q, cut),
    c('scatter, markers; value axis 20 to 80', group.scatter([S('scatter', 0, out, ORANGE, { xs: [1, 2, 3, 4, 5], spPr: sp(ln(25400, ORANGE)) })], [1, 2]) + axis('valAx', 1, 2, 'b', {}) + axis('valAx', 2, 1, 'l', range2), cut),
    c('line, linear trend', O({ trendline: `<c:trendline>${sp(ln(19050, '000000'))}<c:trendlineType val="linear"/><c:forward val="2"/><c:dispRSqr val="0"/><c:dispEq val="0"/></c:trendline>` }, [30, 45, 60, 75, 90]) + Q, cut),
    c('column, values; showDLblsOverMax absent', group.bar([S('bar', 0, out, BLUE, { dLbls: val })], [1, 2]) + Q, 'Is the label of the point above the maximum drawn, and where?'),
  ]);

  // ── logerr: automatic range of a log axis, error bars of percent stacks ──
  const range = 'Automatic minimum and maximum of the log axis; base of the columns or areas.';
  const log = (family, vals, o = {}) => {
    const s = S(family, 0, vals, BLUE);
    return c(`${family === 'bar' ? 'column' : family}, ${vals[0]} to ${vals[4]}, base ${o.log ?? 10}`, group[family]([s], [1, 2]) + catVal({}, { log: 10, ...o }), range);
  };
  const err = (type, amount) => `<c:errBars><c:errDir val="y"/><c:errBarType val="both"/><c:errValType val="${type}"/><c:noEndCap val="0"/><c:val val="${amount}"/>${sp(ln(9525, '000000'))}</c:errBars>`;
  const bare = (family, xml) => (family === 'line' || family === 'area' ? xml : xml.replace('<c:errDir val="y"/>', ''));
  const share = (family, type, amount) => c(`percent ${family === 'bar' ? 'column' : family}, ${type} ${amount}`, group[family]([
    S(family, 0, [250, 100, 30, 200, 90], BLUE, { errBars: bare(family, err(type, amount)) }), S(family, 1, [150, 300, 10, 200, 110], ORANGE)], [1, 2], { grouping: 'percentStacked' }) + catVal({}, { code: '0%' }), 'Length of the error bars against the axis.');
  add('logerr', 'Log axes and error bars of percent stacks', 'Automatic value axis scale', [
    ...[[5, 20, 60, 200, 500], [20, 90, 300, 900, 3000], [0.3, 1, 4, 15, 40], [120, 200, 400, 600, 900], [0.002, 0.003, 0.0035, 0.004, 0.005]].map((vals) => log('line', vals)),
    log('line', [3, 7, 15, 30, 50], { log: 2 }),
    log('bar', [5, 20, 60, 200, 500]), log('area', [5, 20, 60, 200, 500]),
    share('line', 'fixedVal', 40), share('line', 'percentage', 20), share('area', 'fixedVal', 40), share('bar', 'fixedVal', 40),
  ]);
}

// A combination Office may refuse would take its whole deck down, so each
// of these charts is a file of its own.
const ALONE = new Set(['column, scatter on the same primary axes', 'line, scatter on the same primary axes', 'area, scatter on the same primary axes',
  'column + bubble on the same axes', 'column + pie', 'line, crossBetween omitted', 'horizontal bar, area']);
for (const d of [...decks]) {
  const alone = d.cases.filter((c) => ALONE.has(c.label));
  d.cases = d.cases.filter((c) => !ALONE.has(c.label));
  for (const c of alone) decks.push({ ...d, name: `alone-${c.id}`, cases: [{ ...c, question: `${c.question} Does Office open the file without repair?` }] });
}
const index = [];
for (const { name, title, box, cases } of decks) {
  const parts = deck(title, cases);
  const file = `chart-2332-${name}.pptx`;
  const bytes = zipStored(parts);
  checkPackage(bytes);
  writeFileSync(new URL(file, import.meta.url), bytes);
  let used = 13, row = -1, key = null;
  for (const c of cases) {
    const w = c.w ?? 3, rowKey = c.rowKey ?? '';
    if (used + w > 12 || rowKey !== key) { row += 1; used = 0; key = rowKey; }
    index.push({ id: c.id, file, slide: Math.floor(row / 3) + 1, row: (row % 3) + 1, column: used + 1, checkbox: box, parameter: c.label, question: c.question });
    used += w;
  }
}
writeFileSync(new URL('cases.json', import.meta.url), `${JSON.stringify(index, null, 1)}\n`);
console.log(`${decks.length} decks, ${index.length} charts`);
