// Builds the date-system controls of issue 2332 next to this file:
//   node tests/controls/chart-2332/build-1904.mjs
// c:date1904 absent, without val, 0 and 1, in workbooks of both date systems.
// Every category is the serial 45292: 2024-01-01 in the 1900 date system,
// 2028-01-02 in the 1904 one.
import { writeFileSync } from 'node:fs';
import { DOCX, XLSX } from '../../corpus/lib/grid.mjs';
import { A_NS, WP_NS } from '../../corpus/lib/drawing.mjs';
import { R_NS, docxPackage, header } from '../../corpus/lib/docx.mjs';
import { relationships } from '../../corpus/lib/opc.mjs';
import { checkPackage } from '../../corpus/lib/package-check.mjs';
import { R, sheet } from '../../corpus/lib/xlsx.mjs';
import { XML_DECL } from '../../corpus/lib/xml.mjs';
import { zipStored } from '../../corpus/lib/zip.mjs';
import { CHART_CT, axis, chart, deck, group, num, ser } from './lib.mjs';

const SERIALS = [45292, 45293, 45294], VALUES = [20, 60, 40], CODE = 'yyyy\\-mm\\-dd';
const STATES = [['absent', ''], ['val omitted', '<c:date1904/>'], ['val 0', '<c:date1904 val="0"/>'], ['val 1', '<c:date1904 val="1"/>']];
const pts = (list) => `<c:ptCount val="${list.length}"/>${list.map((x, i) => `<c:pt idx="${i}"><c:v>${x}</c:v></c:pt>`).join('')}`;
const ref = (f, list, code) => `<c:numRef><c:f>${f}</c:f><c:numCache><c:formatCode>${code}</c:formatCode>${pts(list)}</c:numCache></c:numRef>`;

/** Line chart on a date axis; refs: data from cells instead of literals. */
function dateChart(state, refs, tail = '') {
  let xml = chart(group.line([ser('line', 0, { vals: VALUES, dates: SERIALS })], [1, 2])
    + axis('dateAx', 1, 2, 'b', { code: CODE, base: 'days', major: 1, majorTime: 'days' })
    + axis('valAx', 2, 1, 'l', { min: 0, max: 80, major: 20 }), { sz: 800 });
  if (refs) xml = xml.replace(num(SERIALS, CODE), ref(refs[0], SERIALS, CODE)).replace(num(VALUES), ref(refs[1], VALUES, 'General'));
  return xml.replace('<c:roundedCorners', `${state}<c:roundedCorners`).replace('</c:chartSpace>', `${tail}</c:chartSpace>`);
}
const index = [];
const write = (file, parts) => {
  const bytes = zipStored(parts);
  checkPackage(bytes);
  writeFileSync(new URL(file, import.meta.url), bytes);
};
const system = (is1904) => (is1904 ? '1904' : '1900');
/** lib/xlsx.mjs writes no workbookPr; the 1904 date system is set there. */
const setSystem = (parts, is1904) => {
  if (is1904) parts['xl/workbook.xml'] = parts['xl/workbook.xml'].replace(/(<workbook [^>]*>)/, '$1<workbookPr date1904="1"/>');
  return parts;
};
const question = 'Which date system do the axis labels use: 2024-01-01 (1900) or 2028-01-02 (1904)?';

for (const is1904 of [false, true]) {
  const name = `date1904-wb${system(is1904)}`, file = `chart-2332-${name}.xlsx`;
  const s = sheet({
    id: name, title: `Date system, ${system(is1904)} workbook`, verify: `Every chart starts at serial ${SERIALS[0]}. Left: data from cells B7:C9. Right: literal data.`,
    cols: [['A', XLSX.MARGIN_COL], ...'BCDEFGHI'.split('').map((c) => [c, XLSX.MODULE])],
  });
  s.set('B6', 'Date', { font: 'captionBold' }).set('C6', 'Value', { font: 'captionBold' });
  SERIALS.forEach((serial, i) => s.set(`B${7 + i}`, serial, { numFmt: 14 }).set(`C${7 + i}`, VALUES[i]));
  const parts = {}, overrides = {}, rels = [], anchors = [];
  STATES.forEach(([label, state], row) => [true, false].forEach((cells, col) => {
    const n = row * 2 + col + 1, top = 10 + row * 13;
    const id = `${name}-${String(n).padStart(2, '0')}`;
    const parameter = `c:date1904 ${label}, ${cells ? 'cell references' : 'literal data'}`;
    s.set(`${col ? 'F' : 'B'}${top + 1}`, `${id} ${parameter}`, { font: 'caption' });
    const mark = (tag, c, r) => `<xdr:${tag}><xdr:col>${c}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
    anchors.push(`<xdr:twoCellAnchor>${mark('from', col ? 5 : 1, top + 1)}${mark('to', col ? 9 : 5, top + 12)}<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${n + 1}" name="${id}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>`
      + '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">'
      + `<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ${R} r:id="rId${n}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`);
    parts[`xl/charts/chart${n}.xml`] = dateChart(state, cells && [`'${name}'!$B$7:$B$9`, `'${name}'!$C$7:$C$9`]);
    overrides[`xl/charts/chart${n}.xml`] = CHART_CT;
    rels.push([`rId${n}`, 'chart', `../charts/chart${n}.xml`]);
    index.push({ id, file, page: 1, row: row + 1, column: col + 1, parameter: `${system(is1904)} workbook, ${parameter}`, question });
  }));
  parts['xl/drawings/drawing1.xml'] = `${XML_DECL}<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${anchors.join('')}</xdr:wsDr>`;
  parts['xl/drawings/_rels/drawing1.xml.rels'] = relationships(rels);
  overrides['xl/drawings/drawing1.xml'] = 'application/vnd.openxmlformats-officedocument.drawing+xml';
  s.sheetPr('<pageSetUpPr fitToPage="1"/>');
  s.after('<pageSetup orientation="portrait" fitToWidth="1" fitToHeight="1"/><drawing r:id="rId1"/>');
  s.attach({ parts, overrides, sheetRels: [['rId1', 'drawing', '../drawings/drawing1.xml']] });
  write(file, setSystem(s.build(), is1904));
}

/** One Word document; charts: [label, state, embedded workbook of the 1904 system or null], two per row. */
function word(name, verify, charts, finish = (pkg) => pkg) {
  const file = `chart-2332-${name}.docx`;
  const parts = {}, overrides = {}, rels = [], blocks = [], cx = DOCX.emu(DOCX.span(1, 2)), cy = DOCX.emu(9 * DOCX.LINE);
  const text = (t) => `<w:r><w:rPr><w:sz w:val="${DOCX.TYPE.caption.sz}"/></w:rPr><w:t xml:space="preserve">${t}</w:t></w:r>`;
  for (let i = 0; i < charts.length; i += 2) {
    const labels = [], runs = [], row = i / 2;
    charts.slice(i, i + 2).forEach(([label, state, is1904], col) => {
      const n = i + col + 1, id = `${name}-${String(n).padStart(2, '0')}`, embedded = is1904 != null;
      parts[`word/charts/chart${n}.xml`] = dateChart(state, embedded && ['Sheet1!$B$7:$B$9', 'Sheet1!$C$7:$C$9'], embedded ? '<c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData>' : '');
      if (embedded) {
        // Every chart has a workbook of its own, as Word writes them.
        const book = sheet({ id: 'Sheet1', title: 'Data', verify: 'Chart data', cols: [['A', XLSX.MODULE], ['B', XLSX.MODULE], ['C', XLSX.MODULE]] });
        SERIALS.forEach((serial, k) => book.set(`B${7 + k}`, serial, { numFmt: 14 }).set(`C${7 + k}`, VALUES[k]));
        parts[`word/embeddings/Microsoft_Excel_Worksheet${n}.xlsx`] = zipStored(setSystem(book.build(), is1904));
        parts[`word/charts/_rels/chart${n}.xml.rels`] = relationships([['rId1', 'package', `../embeddings/Microsoft_Excel_Worksheet${n}.xlsx`]]);
      }
      overrides[`word/charts/chart${n}.xml`] = CHART_CT;
      rels.push([`rId${n + 10}`, 'chart', `charts/chart${n}.xml`]);
      labels.push(`${id} ${label}${embedded ? `, ${system(is1904)}` : ''}`);
      runs.push(`<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="${n}" name="${id}"/>`
        + '<wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">'
        + `<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId${n + 10}"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`);
      index.push({ id, file, page: 1, row: row + 1, column: col + 1, parameter: `c:date1904 ${label}, ${embedded ? `${system(is1904)} embedded workbook` : 'literal data, no workbook'}`, question });
    });
    const tabs = [['left', DOCX.colStart(3)]], tab = '<w:r><w:tab/></w:r>';
    blocks.push({ kind: 'p', at: 11 + row * 11, tabs, runs: [text(labels[0]), tab, text(labels[1])], height: 1 },
      { kind: 'p', lineAuto: true, height: 9, tabs, runs: [runs[0], tab, runs[1]] });
  }
  write(file, finish(docxPackage([...header({ id: name, title: 'Date system', verify: [...verify, `Every chart starts at serial ${SERIALS[0]}: 2024-01-01`, 'or 2028-01-02.'] }), ...blocks], {
    ns: [R_NS, WP_NS, A_NS], parts, rels, overrides,
    defaults: charts.some(([, , w]) => w != null) ? { xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' } : {},
  })));
}
// The literal file is apart: Word could not export the one with workbooks once.
word('date1904-word', ['Literal data, no embedded workbook.'], STATES.map(([label, state]) => [label, state, null]));
word('date1904-word-embedded', ['Left: embedded workbook of the 1900 date system.', 'Right: embedded workbook of the 1904 one.'], STATES.flatMap(([label, state]) => [[label, state, false], [label, state, true]]));

// Office 2007 omits c:date1904 in the charts it writes. Does the version that
// a file names change the reading of an absent element, or does any extended
// properties part?
const named = (application, version) => (pkg) => ({
  ...pkg,
  'docProps/app.xml': `${XML_DECL}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>${application}</Application>${version ? `<AppVersion>${version}</AppVersion>` : ''}</Properties>`,
  '_rels/.rels': pkg['_rels/.rels'].replace('</Relationships>', '<Relationship Id="rIdApp" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>'),
  '[Content_Types].xml': pkg['[Content_Types].xml'].replace('</Types>', '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>'),
});
for (const [key, title, version] of [['2007', 'Office 2007', '12.0000'], ['v16', 'version 16', '16.0000'], ['noversion', 'no version', null]]) {
  const states = [STATES[0], STATES[2]];
  word(`date1904-word-${key}`, [`docProps/app.xml names ${title}.`], states.map(([label, state]) => [label, state, false]), named('Microsoft Office Word', version));
  const cases = states.map(([label, state], i) => ({ id: `date1904-pptx-${key}-0${i + 1}`, label: `c:date1904 ${label}, ${title}`, xml: dateChart(state) }));
  const file = `chart-2332-date1904-pptx-${key}.pptx`;
  write(file, named('Microsoft Office PowerPoint', version)(deck(`Date system, ${title}`, cases)));
  cases.forEach(({ id, label }, i) => index.push({ id, file, slide: 1, row: 1, column: 1 + 3 * i, parameter: label, question }));
}

writeFileSync(new URL('cases-1904.json', import.meta.url), `${JSON.stringify(index, null, 1)}\n`);
console.log(`${index.length} charts`);
