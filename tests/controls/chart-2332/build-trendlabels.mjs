// Place and text of trendline equations in Excel, Word and PowerPoint: the
// same charts in a workbook, a document and a deck.
// node build-trendlabels.mjs
import { writeFileSync } from 'node:fs';
import { DOCX, XLSX } from '../../corpus/lib/grid.mjs';
import { A_NS, WP_NS } from '../../corpus/lib/drawing.mjs';
import { R_NS, docxPackage, header } from '../../corpus/lib/docx.mjs';
import { relationships } from '../../corpus/lib/opc.mjs';
import { checkPackage } from '../../corpus/lib/package-check.mjs';
import { R, sheet } from '../../corpus/lib/xlsx.mjs';
import { XML_DECL } from '../../corpus/lib/xml.mjs';
import { zipStored } from '../../corpus/lib/zip.mjs';
import { BLUE, CHART_CT, ORANGE, RED, axis, catVal, chart, deck, group, ln, ser, sp, v } from './lib.mjs';

const trend = (type, o = {}) => `<c:trendline>${sp(ln(12700, RED))}<c:trendlineType val="${type}"/>${v('order', o.order)}${v('forward', o.forward)}${v('intercept', o.at)}<c:dispRSqr val="${o.r2 ? 1 : 0}"/><c:dispEq val="1"/><c:trendlineLbl><c:numFmt formatCode="${o.code ?? '0.000'}" sourceLinked="0"/></c:trendlineLbl></c:trendline>`;
const A = [30, 45, 60, 25, 70], DOWN = [70, 42, 30, 26, 20];
const eq = (type, o = {}) => chart(group[o.kind ?? 'line']([ser(o.kind ?? 'line', 0, { vals: o.vals ?? A, xs: [1, 2, 3, 4, 5], color: o.kind === 'bar' ? BLUE : ORANGE, trendline: trend(type, o) })], [1, 2])
  + (o.kind === 'scatter' ? axis('valAx', 1, 2, 'b', { min: 0, max: 8 }) + axis('valAx', 2, 1, 'l') : catVal(o.cat, o.val)), { sz: o.sz });
const C = [
  ['linear', eq('linear')], ['linear, falling, R2', eq('linear', { vals: DOWN, r2: 1 })],
  ['linear, 12 pt', eq('linear', { sz: 1200 })], ['column, linear', eq('linear', { kind: 'bar' })],
  ['linear, forward 2', eq('linear', { forward: 2 })], ['linear, last value blank', eq('linear', { vals: [30, 45, 60, 25, null] })],
  ['linear, ends at the maximum', eq('linear', { vals: [10, 20, 30, 40, 50], val: { min: 0, max: 50 } })], ['linear, categories reversed', eq('linear', { cat: { orient: 'maxMin' } })],
  ['scatter, linear, axis to 8', eq('linear', { kind: 'scatter' })], ['linear, intercept 0, General, R2', eq('linear', { at: 0, r2: 1, code: 'General' })],
  ['linear, y = x', eq('linear', { vals: [1, 2, 3, 4, 5], code: 'General' })], ['linear, constant, R2', eq('linear', { vals: [5, 5, 5, 5, 5], r2: 1, code: 'General' })],
  ['logarithmic', eq('log')], ['polynomial 2, R2', eq('poly', { order: 2, r2: 1 })],
  ['exponential, falling, 12 pt', eq('exp', { vals: DOWN, sz: 1200 })], ['power, R2', eq('power', { r2: 1 })],
];
const question = 'Text of the equation, and where it stands beside the end of the line.', index = [];
const cases = (name) => C.map(([label, xml], i) => ({ id: `${name}-${String(i + 1).padStart(2, '0')}`, label, xml }));
const write = (file, parts) => { const bytes = zipStored(parts); checkPackage(bytes); writeFileSync(new URL(file, import.meta.url), bytes); };
const graphic = (rid) => `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ${R} r:id="${rid}"/></a:graphicData></a:graphic>`;

{ // PowerPoint
  const file = 'chart-2332-trendlabels.pptx', list = cases('trendlabels-p');
  write(file, deck('Places of trendline equations', list));
  list.forEach(({ id, label }, i) => index.push({ id, file, slide: Math.floor(i / 12) + 1, row: Math.floor(i % 12 / 4) + 1, column: i % 4 * 3 + 1, parameter: label, question }));
}
{ // Excel
  const name = 'trendlabels-x', file = 'chart-2332-trendlabels.xlsx';
  const s = sheet({ id: name, title: 'Places of trendline equations', verify: question, cols: [['A', XLSX.MARGIN_COL], ...'BCDEFGHIJKLMNOPQ'.split('').map((c) => [c, XLSX.MODULE])] });
  const parts = {}, overrides = {}, rels = [], anchors = [];
  cases(name).forEach(({ id, label, xml }, i) => {
    const n = i + 1, row = Math.floor(i / 4), col = i % 4, top = 5 + row * 13, left = 1 + col * 4;
    s.set(`${'BFJN'[col]}${top + 1}`, `${id} ${label}`, { font: 'caption' });
    const mark = (tag, c, r) => `<xdr:${tag}><xdr:col>${c}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
    anchors.push(`<xdr:twoCellAnchor>${mark('from', left, top + 1)}${mark('to', left + 4, top + 12)}<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${n + 1}" name="${id}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>`
      + `<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>${graphic(`rId${n}`)}</xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`);
    parts[`xl/charts/chart${n}.xml`] = xml; overrides[`xl/charts/chart${n}.xml`] = CHART_CT;
    rels.push([`rId${n}`, 'chart', `../charts/chart${n}.xml`]);
    index.push({ id, file, page: 1, row: row + 1, column: col + 1, parameter: label, question });
  });
  parts['xl/drawings/drawing1.xml'] = `${XML_DECL}<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${anchors.join('')}</xdr:wsDr>`;
  parts['xl/drawings/_rels/drawing1.xml.rels'] = relationships(rels);
  overrides['xl/drawings/drawing1.xml'] = 'application/vnd.openxmlformats-officedocument.drawing+xml';
  s.sheetPr('<pageSetUpPr fitToPage="1"/>');
  s.after('<pageSetup orientation="landscape" fitToWidth="1" fitToHeight="1"/><drawing r:id="rId1"/>');
  s.attach({ parts, overrides, sheetRels: [['rId1', 'drawing', '../drawings/drawing1.xml']] });
  write(file, s.build());
}
{ // Word: the first eight charts
  const name = 'trendlabels-w', file = 'chart-2332-trendlabels.docx', charts = cases(name).slice(0, 8);
  const parts = {}, overrides = {}, rels = [], blocks = [], cx = DOCX.emu(DOCX.span(1, 2)), cy = DOCX.emu(9 * DOCX.LINE);
  const text = (t) => `<w:r><w:rPr><w:sz w:val="${DOCX.TYPE.caption.sz}"/></w:rPr><w:t xml:space="preserve">${t}</w:t></w:r>`;
  for (let i = 0; i < charts.length; i += 2) {
    const row = i / 2, tabs = [['left', DOCX.colStart(3)]], tab = '<w:r><w:tab/></w:r>';
    const runs = charts.slice(i, i + 2).map(({ id, label, xml }, col) => {
      const n = i + col + 1;
      parts[`word/charts/chart${n}.xml`] = xml; overrides[`word/charts/chart${n}.xml`] = CHART_CT;
      rels.push([`rId${n + 10}`, 'chart', `charts/chart${n}.xml`]);
      index.push({ id, file, page: 1, row: row + 1, column: col + 1, parameter: label, question });
      return `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="${n}" name="${id}"/><wp:cNvGraphicFramePr/>${graphic(`rId${n + 10}`)}</wp:inline></w:drawing></w:r>`;
    });
    const labels = charts.slice(i, i + 2).map(({ id, label }) => text(`${id} ${label}`));
    blocks.push({ kind: 'p', at: 11 + row * 11, tabs, runs: [labels[0], tab, labels[1]], height: 1 }, { kind: 'p', lineAuto: true, height: 9, tabs, runs: [runs[0], tab, runs[1]] });
  }
  write(file, docxPackage([...header({ id: name, title: 'Places of trendline equations', verify: [question] }), ...blocks], { ns: [R_NS, WP_NS, A_NS], parts, rels, overrides }));
}
writeFileSync(new URL('cases-trendlabels.json', import.meta.url), `${JSON.stringify(index, null, 1)}\n`);
console.log(index.length, 'charts');
