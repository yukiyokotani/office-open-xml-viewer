// Category labels with an authored angle.
// node build-turned.mjs
import { writeFileSync } from 'node:fs';
import { checkPackage } from '../../corpus/lib/package-check.mjs';
import { zipStored } from '../../corpus/lib/zip.mjs';
import { BLUE, GREEN, ORANGE, axis, chart, deck, group, richTitle, secondary, ser } from './lib.mjs';

const VALS = [30, 45, 60, 25, 70], WORDS = ['Alpha', 'Bravo two', 'Charlie three', 'Delta', 'Echo five'], LONG = VALS.map((_, i) => `Category number ${i + 1} with a long name`);
const DATES = [45000, 45001, 45003, 45006, 45007], COLOR = { line: ORANGE, bar: BLUE, area: GREEN };
const txPr = (deg, sz) => `<c:txPr><a:bodyPr rot="${deg * 60000}" vert="horz"/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${sz}"/></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>`;
/** Turns the labels of the axis with this id. */
const turn = (xml, id, deg, sz = 700) => xml.replace(new RegExp(`(<c:axId val="${id}"/><c:scaling>(?:(?!</c:spPr>).)*</c:spPr>)(?=<c:crossAx)`), `$1${txPr(deg, sz)}`);
const T = (deg, o = {}) => {
  const kind = o.kind ?? 'line', bars = o.dir === 'bar', data = o.dates ? { dates: DATES, dateCode: 'm/d/yyyy' } : { cats: o.cats ?? WORDS };
  return chart(turn(group[kind]([ser(kind, 0, { vals: o.vals ?? VALS, color: COLOR[kind], ...data })], [1, 2], bars ? { dir: 'bar' } : {})
    + axis(o.dates ? 'dateAx' : 'catAx', 1, 2, bars ? 'l' : 'b', o.dates ? { code: 'm/d/yyyy', ...o.cat } : o.cat) + axis('valAx', 2, 1, bars ? 'b' : 'l', o.val), 1, deg, o.sz));
};
const TOP = { val: {}, cat: { crosses: 'max' } }, SCATTER = (deg) => chart(turn(group.scatter([ser('scatter', 0, { xs: [1, 2, 3, 4], vals: VALS.slice(0, 4), color: ORANGE })], [1, 2])
  + axis('valAx', 1, 2, 'b', { code: '#,##0.00' }) + axis('valAx', 2, 1, 'l'), 1, deg));
const STOCK = (deg) => chart(turn(group.stock([[60, 70, 65, 50, 80], [30, 45, 20, 25, 40], [40, 60, 30, 45, 70]].map((vals, i) => ser('stock', i, { vals, cats: WORDS })), [1, 2], { extra: '<c:hiLowLines/>' })
  + axis('catAx', 1, 2, 'b') + axis('valAx', 2, 1, 'l'), 1, deg));
const SECOND = (deg) => chart(turn(group.bar([ser('bar', 0, { vals: VALS, color: BLUE })], [1, 2]) + group.line([ser('line', 1, { vals: VALS.map(x => x / 2), color: ORANGE, cats: WORDS })], [3, 4])
  + axis('catAx', 1, 2, 'b') + axis('valAx', 2, 1, 'l') + secondary({ hidden: false, crosses: 'max' }).replace('<c:axPos val="b"/>', '<c:axPos val="t"/>'), 3, deg));
const C = [
  ['45 degrees', T(45)], ['-45 degrees', T(-45)], ['90 degrees', T(90)], ['-90 degrees', T(-90)],
  ['20 degrees', T(20)], ['-20 degrees', T(-20)], ['70 degrees', T(70)], ['45 degrees, 14 pt', T(45, { sz: 1400 })],
  ['45 degrees, long names', T(45, { cats: LONG })], ['-45 degrees, long names', T(-45, { cats: LONG })], ['90 degrees, long names', T(90, { cats: LONG })], ['45 degrees, axis title', T(45, { cat: { title: richTitle('Title') } })],
  ['axis at the top, 45 degrees', T(45, TOP)], ['axis at the top, -45 degrees', T(-45, TOP)], ['axis at the top, 90 degrees', T(90, TOP)], ['value axis reversed, 45 degrees', T(45, { val: { orient: 'maxMin' } })],
  ['labels high, 45 degrees', T(45, { cat: { lbl: 'high' } })], ['labels high, -45 degrees', T(-45, { cat: { lbl: 'high' } })], ['labels low, negative values, 45 degrees', T(45, { vals: [30, -45, 60, -25, 70], cat: { lbl: 'low' } })], ['labels next to, negative values, 45 degrees', T(45, { vals: [30, -45, 60, -25, 70] })],
  ['categories reversed, 45 degrees', T(45, { cat: { orient: 'maxMin' } })], ['categories reversed, -45 degrees', T(-45, { cat: { orient: 'maxMin' } })], ['midCat, 45 degrees', T(45, { val: { between: 'midCat' } })], ['area midCat, -45 degrees', T(-45, { kind: 'area', val: { between: 'midCat' } })],
  ['column, 45 degrees', T(45, { kind: 'bar' })], ['column, 90 degrees', T(90, { kind: 'bar' })], ['dates, 45 degrees', T(45, { dates: 1 })], ['dates, column, -45 degrees', T(-45, { dates: 1, kind: 'bar' })],
  ['bars, 45 degrees', T(45, { kind: 'bar', dir: 'bar' })], ['bars, -45 degrees', T(-45, { kind: 'bar', dir: 'bar' })], ['bars, 90 degrees', T(90, { kind: 'bar', dir: 'bar' })], ['bars, axis on the right, 45 degrees', T(45, { kind: 'bar', dir: 'bar', cat: { crosses: 'max' } })],
  ['scatter, 45 degrees', SCATTER(45)], ['scatter, -45 degrees', SCATTER(-45)], ['stock, 45 degrees', STOCK(45)], ['secondary category axis at the top, 45 degrees', SECOND(45)],
];
const file = 'chart-2332-turned.pptx', question = 'Which end of a label is at its tick mark, on which side does it hang, and how much room does it take?';
const list = C.map(([label, xml], i) => ({ id: `turned-${String(i + 1).padStart(2, '0')}`, label, xml }));
if (list.some(({ xml }) => !/rot="-?\d+"/.test(xml))) throw new Error('labels not turned');
const bytes = zipStored(deck('Turned category labels', list));
checkPackage(bytes);
writeFileSync(new URL(file, import.meta.url), bytes);
writeFileSync(new URL('cases-turned.json', import.meta.url), `${JSON.stringify(list.map(({ id, label }, i) => ({ id, file, slide: Math.floor(i / 12) + 1, row: Math.floor(i % 12 / 4) + 1, column: i % 4 * 3 + 1, parameter: label, question })), null, 1)}\n`);
console.log(list.length, 'charts');
