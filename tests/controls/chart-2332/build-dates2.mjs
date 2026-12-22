// Date axes with an authored interval, with month ends on days, and with
// empty date cells: a deck, and a workbook whose charts read cells.
// node build-dates2.mjs
import { writeFileSync } from 'node:fs';
import { XLSX } from '../../corpus/lib/grid.mjs';
import { relationships } from '../../corpus/lib/opc.mjs';
import { checkPackage } from '../../corpus/lib/package-check.mjs';
import { R, sheet } from '../../corpus/lib/xlsx.mjs';
import { XML_DECL } from '../../corpus/lib/xml.mjs';
import { zipStored } from '../../corpus/lib/zip.mjs';
import { BLUE, CHART_CT, GREEN, ORANGE, axis, chart, deck, group, num, ser } from './lib.mjs';

const CODE = 'mm\\/dd\\/yyyy', COLOR = { line: ORANGE, bar: BLUE, area: GREEN };
const days = (n, from = 43850) => Array.from({ length: n }, (_, i) => from + i);
const values = (n) => Array.from({ length: n }, (_, i) => 20 + i * 7 % 50);
const serial = (y, m, d) => Date.UTC(y, m - 1, d) / 86400000 + 25569;
const ENDS = [1, 2, 3, 4, 5, 6].map((m) => serial(2020, m + 1, 0));
const MID = [1, 2, 3, 4, 5, 6].map((m) => serial(2020, m, 17));
const DAY = { base: 'days', major: 1, majorTime: 'days' }, MONTH = { base: 'days', major: 1, majorTime: 'months' };
const dates = (list, cat = {}, o = {}) => {
  const kind = o.kind ?? 'line', vals = o.vals ?? values(list.length);
  let xml = chart(group[kind]([ser(kind, 0, { vals, color: COLOR[kind], dates: list, dateCode: CODE })], [1, 2], o.dir ? { dir: o.dir } : {})
    + axis('dateAx', 1, 2, o.dir ? 'l' : 'b', { code: o.code ?? CODE, ...cat }) + axis('valAx', 2, 1, o.dir ? 'b' : 'l', { between: o.between }), { sz: o.sz });
  if (o.rot != null) xml = xml.replace(/(<c:spPr><a:ln w="6350">.*?<\/c:spPr>)(<c:crossAx val="2"\/>)/, `$1<c:txPr><a:bodyPr rot="${o.rot}" vert="horz"/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="700"/></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>$2`);
  return xml;
};
const L = 'Which dates are labelled, are the labels turned, and where are the tick marks?', B = 'Where does the axis start, and where is the point without a date?';
const D15 = days(15), gap = (list, ...at) => list.map((x, i) => (at.includes(i) ? null : x));
const C = [
  ['15 days, major 1 day', dates(D15, DAY), L],
  ['15 days, no major unit', dates(D15, { base: 'days' }), L],
  ['15 days, major 1 day, column', dates(D15, DAY, { kind: 'bar' }), L],
  ['15 days, major 1 day, area', dates(D15, DAY, { kind: 'area' }), L],
  ['15 days, major 1 day, labels at 0 degrees', dates(D15, DAY, { rot: 0 }), L],
  ['15 days, major 1 day, labels at 45 degrees', dates(D15, DAY, { rot: 2700000 }), L],
  ['15 days, major 1 day, labels at -90 degrees', dates(D15, DAY, { rot: -5400000 }), L],
  ['15 days, major 1 day, 14 pt', dates(D15, DAY, { sz: 1400 }), L],
  ['31 days, major 1 day', dates(days(31), DAY), L],
  ['31 days, major 1 day, labels at 0 degrees', dates(days(31), DAY, { rot: 0 }), L],
  ['90 days, major 1 day', dates(days(90), DAY), L],
  ['90 days, major 7 days', dates(days(90), { ...DAY, major: 7 }), L],
  ['15 days, major 1 day, bars', dates(D15, DAY, { kind: 'bar', dir: 'bar' }), L],
  ['60 days, major 1 day, bars', dates(days(60), DAY, { kind: 'bar', dir: 'bar' }), L],
  ['24 month starts, major 1 month', dates(Array.from({ length: 24 }, (_, i) => serial(2020, i + 1, 1)), { ...MONTH, base: 'months' }), L],
  ['24 month starts, major 1 month, labels at 0 degrees', dates(Array.from({ length: 24 }, (_, i) => serial(2020, i + 1, 1)), { ...MONTH, base: 'months' }, { rot: 0 }), L],
  ['month ends, base days, major 1 month', dates(ENDS, MONTH), L],
  ['month ends, base days, major 1 month, midCat', dates(ENDS, MONTH, { between: 'midCat' }), L],
  ['month ends, base months, major 1 month', dates(ENDS, { ...MONTH, base: 'months' }), L],
  ['month ends, no units', dates(ENDS), L],
  ['17th of each month, base days, major 1 month', dates(MID, MONTH), L],
  ['17th of each month, base days, major 2 months', dates(MID, { ...MONTH, major: 2 }), L],
  ['17th of each month, base days, major 1 month, minimum 1 January', dates(MID, { ...MONTH, min: serial(2020, 1, 1) }), L],
  ['quarters from 15 March, base months, major 1 year', dates(Array.from({ length: 10 }, (_, i) => serial(2020, 3 + 3 * i, 15)), { base: 'months', major: 1, majorTime: 'years' }), L],
  ['no first date', dates(gap(ENDS, 0), {}), B],
  ['no middle date', dates(gap(ENDS, 2), {}), B],
  ['no last date', dates(gap(ENDS, 5), {}), B],
  ['days, no first date, major 1 day', dates(gap(days(6), 0), DAY), B],
  ['days, no middle date', dates(gap(days(6), 2), { base: 'days' }), B],
  ['days, no middle date, column', dates(gap(days(6), 2), { base: 'days' }, { kind: 'bar' }), B],
  ['days, no middle date and value', dates(gap(days(6), 2), { base: 'days' }, { vals: gap(values(6), 2) }), B],
  ['days, no dates at all', dates(gap(days(6), 0, 1, 2, 3, 4, 5), { base: 'days' }), B],
];
const write = (file, parts) => { const bytes = zipStored(parts); checkPackage(bytes); writeFileSync(new URL(file, import.meta.url), bytes); };
const file = 'chart-2332-dates2.pptx', index = [];
const list = C.map(([label, xml, question], i) => ({ id: `dates2-${String(i + 1).padStart(2, '0')}`, label, question, xml }));
write(file, deck('Date axes, part 2', list));
list.forEach(({ id, label, question }, i) => index.push({ id, file, slide: Math.floor(i / 12) + 1, row: Math.floor(i % 12 / 4) + 1, column: i % 4 * 3 + 1, parameter: label, question }));

// Workbook: each chart reads its own pair of columns, where an empty cell is empty.
const book = 'chart-2332-dates2-cells.xlsx', name = 'dates2-cells';
const X = [
  ['15 days, major 1 day', D15, DAY, L], ['15 days, major 1 day, column', D15, DAY, L, 'bar'], ['15 days, no units', D15, {}, L],
  ['month ends, base days, major 1 month', ENDS, MONTH, L], ['no first date', gap(days(6), 0), { base: 'days' }, B], ['no middle date', gap(days(6), 2), { base: 'days' }, B],
  ['no middle date, column', gap(days(6), 2), {}, B, 'bar'], ['no last date', gap(days(6), 5), {}, B], ['text as middle date', days(6).map((x, i) => (i === 2 ? 'n/a' : x)), {}, B],
];
const s = sheet({ id: name, title: 'Date axes that read cells', verify: B, cols: [['A', XLSX.MARGIN_COL], ...'BCDEFGHIJKLMNOPQRSTUVWXYZ'.split('').map((c) => [c, XLSX.MODULE])] });
const parts = {}, overrides = {}, rels = [], anchors = [];
X.forEach(([label, cells, cat, question, kind = 'line'], i) => {
  const n = i + 1, row = Math.floor(i / 3), col = i % 3, top = 5 + row * 13, left = 1 + col * 4, id = `${name}-0${n}`;
  const [dc, vc] = [String.fromCharCode(66 + 2 * i), String.fromCharCode(67 + 2 * i)], first = 50, last = first + cells.length - 1, vals = values(cells.length);
  s.set(`${'BFJ'[col]}${top + 1}`, `${id} ${label}`, { font: 'caption' });
  cells.forEach((x, k) => { if (x != null) s.set(`${dc}${first + k}`, x, typeof x === 'number' ? { numFmt: 14 } : {}); s.set(`${vc}${first + k}`, vals[k]); });
  const cached = cells.map((x) => (typeof x === 'number' ? x : null));
  const points = (xs) => `<c:ptCount val="${xs.length}"/>${xs.map((x, k) => (x == null ? '' : `<c:pt idx="${k}"><c:v>${x}</c:v></c:pt>`)).join('')}`;
  const ref = (c, xs, code) => `<c:numRef><c:f>'${name}'!$${c}$${first}:$${c}$${last}</c:f><c:numCache><c:formatCode>${code}</c:formatCode>${points(xs)}</c:numCache></c:numRef>`;
  const isText = cells.some((x) => typeof x === 'string');
  let xml = dates(cached, cat, { kind, vals });
  xml = xml.replace(num(cached, CODE), isText ? `<c:strRef><c:f>'${name}'!$${dc}$${first}:$${dc}$${last}</c:f><c:strCache>${points(cells)}</c:strCache></c:strRef>` : ref(dc, cached, CODE)).replace(num(vals), ref(vc, vals, 'General'));
  const mark = (tag, c, r) => `<xdr:${tag}><xdr:col>${c}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
  anchors.push(`<xdr:twoCellAnchor>${mark('from', left, top + 1)}${mark('to', left + 4, top + 12)}<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${n + 1}" name="${id}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>`
    + '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">'
    + `<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ${R} r:id="rId${n}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`);
  parts[`xl/charts/chart${n}.xml`] = xml; overrides[`xl/charts/chart${n}.xml`] = CHART_CT;
  rels.push([`rId${n}`, 'chart', `../charts/chart${n}.xml`]);
  index.push({ id, file: book, page: 1, row: row + 1, column: col + 1, parameter: label, question });
});
parts['xl/drawings/drawing1.xml'] = `${XML_DECL}<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${anchors.join('')}</xdr:wsDr>`;
parts['xl/drawings/_rels/drawing1.xml.rels'] = relationships(rels);
overrides['xl/drawings/drawing1.xml'] = 'application/vnd.openxmlformats-officedocument.drawing+xml';
s.sheetPr('<pageSetUpPr fitToPage="1"/>');
s.after('<pageSetup orientation="landscape" fitToWidth="1" fitToHeight="1"/><drawing r:id="rId1"/>');
s.attach({ parts, overrides, sheetRels: [['rId1', 'drawing', '../drawings/drawing1.xml']] });
write(book, s.build());
writeFileSync(new URL('cases-dates2.json', import.meta.url), `${JSON.stringify(index, null, 2)}\n`);
console.log(index.length, 'charts');
