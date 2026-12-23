// First value axis reversed beside a visible second category axis, the same
// eight charts for PowerPoint, Word and Excel.
// node build-reversed.mjs
import { writeFileSync } from 'node:fs';
import { DOCX, XLSX } from '../../corpus/lib/grid.mjs';
import { A_NS, WP_NS } from '../../corpus/lib/drawing.mjs';
import { R_NS, docxPackage, header } from '../../corpus/lib/docx.mjs';
import { relationships } from '../../corpus/lib/opc.mjs';
import { checkPackage } from '../../corpus/lib/package-check.mjs';
import { R, sheet } from '../../corpus/lib/xlsx.mjs';
import { XML_DECL } from '../../corpus/lib/xml.mjs';
import { zipStored } from '../../corpus/lib/zip.mjs';
import { BLUE, CHART_CT, GREEN, VIOLET, catVal, chart, deck, group, richTitle, secondary, ser } from './lib.mjs';

const K = ['K', 'L', 'M', 'N', 'O'], S = [300, 450, 600, 250, 700];
const bars = group.bar([ser('bar', 0, { vals: [20, 25, 20, 40, 35], color: BLUE })], [1, 2]);
const line = group.line([ser('line', 1, { vals: S, color: VIOLET, cats: K })], [3, 4]);
const columns = group.bar([ser('bar', 1, { vals: S, color: GREEN, cats: K })], [3, 4]);
const down = { orient: 'maxMin' };
const axes = (cat1 = {}, cat2 = {}, val2 = {}) => catVal(cat1, down) + secondary({ hidden: false, ...cat2 }, val2);
const title = (text) => ({ title: richTitle(text) });
const CASES = [
  ['line on the second axes', bars + line + axes()],
  ['columns on the second axes', bars + columns + axes()],
  ['first labels low', bars + line + axes({ lbl: 'low' })],
  ['first labels high', bars + line + axes({ lbl: 'high' })],
  ['both value axes reversed', bars + line + axes({}, {}, down)],
  ['second axis crosses at the maximum', bars + line + axes({}, { crosses: 'max' })],
  ['both category axis titles', bars + columns + axes(title('First'), title('Second'))],
  ['second category axis deleted', bars + line + axes({}, { hidden: true })],
].map(([label, plot]) => ({ label, xml: chart(plot, { sz: 800 }) }));
const question = 'Places of the labels and titles of both category axes, and height of the plot.';
const URI = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const index = [];
const write = (ext, parts, place) => {
  const file = `chart-2332-reversed.${ext}`, bytes = zipStored(parts);
  checkPackage(bytes);
  writeFileSync(new URL(file, import.meta.url), bytes);
  CASES.forEach(({ label }, i) => index.push({ id: name(ext, i), file, ...place(i), parameter: label, question }));
};
const name = (ext, i) => `reversed-${ext}-0${i + 1}`;
const half = (i) => ({ page: 1, row: Math.floor(i / 2) + 1, column: i % 2 + 1 });

write('pptx', deck('First value axis reversed', CASES.map((c, i) => ({ ...c, id: name('pptx', i) }))),
  (i) => ({ slide: 1, row: Math.floor(i / 4) + 1, column: i % 4 * 3 + 1 }));

{
  const parts = {}, overrides = {}, rels = [], blocks = [], cx = DOCX.emu(DOCX.span(1, 2)), cy = DOCX.emu(9 * DOCX.LINE);
  const text = (t) => `<w:r><w:rPr><w:sz w:val="${DOCX.TYPE.caption.sz}"/></w:rPr><w:t xml:space="preserve">${t}</w:t></w:r>`;
  const tabs = [['left', DOCX.colStart(3)]], tab = '<w:r><w:tab/></w:r>';
  const runs = CASES.map(({ xml }, i) => {
    parts[`word/charts/chart${i + 1}.xml`] = xml;
    overrides[`word/charts/chart${i + 1}.xml`] = CHART_CT;
    rels.push([`rId${i + 11}`, 'chart', `charts/chart${i + 1}.xml`]);
    return `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="${i + 1}" name="${name('docx', i)}"/>`
      + `<wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="${URI}"><c:chart xmlns:c="${URI}" r:id="rId${i + 11}"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
  });
  const caption = (i) => text(`${name('docx', i)} ${CASES[i].label}`);
  for (let i = 0; i < CASES.length; i += 2) {
    blocks.push({ kind: 'p', at: 11 + i / 2 * 11, tabs, runs: [caption(i), tab, caption(i + 1)], height: 1 },
      { kind: 'p', lineAuto: true, height: 9, tabs, runs: [runs[i], tab, runs[i + 1]] });
  }
  write('docx', docxPackage([...header({ id: 'chart-2332-reversed', title: 'First value axis reversed', verify: [question] }), ...blocks],
    { ns: [R_NS, WP_NS, A_NS], parts, rels, overrides }), half);
}

{
  const s = sheet({
    id: 'reversed', title: 'First value axis reversed', verify: question,
    cols: [['A', XLSX.MARGIN_COL], ...'BCDEFGHI'.split('').map((c) => [c, XLSX.MODULE])],
  });
  const parts = {}, overrides = {}, rels = [];
  const anchors = CASES.map(({ label, xml }, i) => {
    const right = i % 2, top = 6 + Math.floor(i / 2) * 13;
    s.set(`${right ? 'F' : 'B'}${top + 1}`, `${name('xlsx', i)} ${label}`, { font: 'caption' });
    const mark = (tag, c, r) => `<xdr:${tag}><xdr:col>${c}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
    parts[`xl/charts/chart${i + 1}.xml`] = xml;
    overrides[`xl/charts/chart${i + 1}.xml`] = CHART_CT;
    rels.push([`rId${i + 1}`, 'chart', `../charts/chart${i + 1}.xml`]);
    return `<xdr:twoCellAnchor>${mark('from', right ? 5 : 1, top + 1)}${mark('to', right ? 9 : 5, top + 12)}<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${i + 2}" name="${name('xlsx', i)}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>`
      + `<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${URI}"><c:chart xmlns:c="${URI}" ${R} r:id="rId${i + 1}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`;
  });
  parts['xl/drawings/drawing1.xml'] = `${XML_DECL}<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${anchors.join('')}</xdr:wsDr>`;
  parts['xl/drawings/_rels/drawing1.xml.rels'] = relationships(rels);
  overrides['xl/drawings/drawing1.xml'] = 'application/vnd.openxmlformats-officedocument.drawing+xml';
  s.sheetPr('<pageSetUpPr fitToPage="1"/>');
  s.after('<pageSetup orientation="portrait" fitToWidth="1" fitToHeight="1"/><drawing r:id="rId1"/>');
  s.attach({ parts, overrides, sheetRels: [['rId1', 'drawing', '../drawings/drawing1.xml']] });
  write('xlsx', s.build(), half);
}

writeFileSync(new URL('cases-reversed.json', import.meta.url), `${JSON.stringify(index, null, 2)}\n`);
console.log(index.length, 'charts');
