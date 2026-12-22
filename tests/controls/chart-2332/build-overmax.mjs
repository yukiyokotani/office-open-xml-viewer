// Labels of points above the maximum of the value axis: c:showDLblsOverMax
// absent, 0 and 1, in PowerPoint, in a deck that names Office 2007 and in Excel.
// node build-overmax.mjs
import { writeFileSync } from 'node:fs';
import { XLSX } from '../../corpus/lib/grid.mjs';
import { relationships } from '../../corpus/lib/opc.mjs';
import { checkPackage } from '../../corpus/lib/package-check.mjs';
import { R, sheet } from '../../corpus/lib/xlsx.mjs';
import { XML_DECL } from '../../corpus/lib/xml.mjs';
import { zipStored } from '../../corpus/lib/zip.mjs';
import { BLUE, CHART_CT, GREEN, ORANGE, axis, catVal, chart, deck, group, ser } from './lib.mjs';

const index = [], question = 'Is the label of a point above the maximum of 80 drawn, and where?';
const i = (label) => label.startsWith('bubble') ? 'Which bubbles are drawn, and are they cut at the plot edge?' : question;
const write = (file, parts) => {
  const bytes = zipStored(parts);
  checkPackage(bytes);
  writeFileSync(new URL(file, import.meta.url), bytes);
};
const dLbls = '<c:dLbls><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>';
const S = (kind, i, vals, color) => ser(kind, i, { vals, color, w: 28575, dLbls });
const PLOTS = [
  ['column', () => group.bar([S('bar', 0, [40, 95, 50, 85, 60], BLUE)], [1, 2])],
  ['line', () => group.line([S('line', 0, [40, 95, 50, 85, 60], ORANGE)], [1, 2])],
  ['stacked column', () => group.bar([S('bar', 0, [40, 30, 50, 20, 95], BLUE), S('bar', 1, [20, 60, 20, 95, 10], GREEN)], [1, 2], { grouping: 'stacked' })],
];
const STATES = [['absent', ''], ['val 0', '<c:showDLblsOverMax val="0"/>'], ['val 1', '<c:showDLblsOverMax val="1"/>']];
const cases = (name) => STATES.flatMap(([state, xml], row) => PLOTS.map(([label, plot], col) => ({
  id: `${name}-${String(row * 3 + col + 1).padStart(2, '0')}`, row, col,
  label: `${label}; showDLblsOverMax ${state}`,
  xml: chart(plot() + catVal({}, { min: 0, max: 80 })).replace('<c:dispBlanksAs val="gap"/>', `$&${xml}`),
})));
const app2007 = (pkg) => ({
  ...pkg,
  'docProps/app.xml': `${XML_DECL}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Microsoft Office PowerPoint</Application><AppVersion>12.0000</AppVersion></Properties>`,
  '_rels/.rels': pkg['_rels/.rels'].replace('</Relationships>', '<Relationship Id="rIdApp" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>'),
  '[Content_Types].xml': pkg['[Content_Types].xml'].replace('</Types>', '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>'),
});
for (const [name, title, finish] of [['overmax', 'Labels above the axis maximum', (pkg) => pkg], ['overmax-2007', 'Labels above the axis maximum, Office 2007', app2007]]) {
  const list = cases(name), file = `chart-2332-${name}.pptx`;
  write(file, finish(deck(title, list.map((c) => ({ ...c, w: 4 })))));
  for (const { id, label, row, col } of list) index.push({ id, file, slide: 1, row: row + 1, column: col * 4 + 1, parameter: label, question });
}
{
  // showDLblsOverMax 0: which end of a bar or band decides, and bubbles beyond the bounds.
  const hide = '<c:showDLblsOverMax val="0"/>', at = (pos) => dLbls.replace('<c:showLegendKey', `<c:dLblPos val="${pos}"/><c:showLegendKey`);
  const P = (kind, i, vals, color, pos) => ser(kind, i, { vals, color, w: 28575, dLbls: pos ? at(pos) : dLbls });
  const one = [40, 95, 50, 85, 60], low = [40, 30, 50, 20, 95], high = [20, 60, 20, 95, 10], over = [60, 70, 75, 79, 85], more = [25, 40, 30, 60, 20];
  const range = { min: 0, max: 80 }, stacked = { grouping: 'stacked' }, bars = catVal({}, range);
  const stack = (a, b, pos, o = {}) => group.bar([P('bar', 0, a, BLUE, pos), P('bar', 1, b, GREEN, pos)], [1, 2], { ...stacked, ...o });
  const bubble = (xs, vals) => group.bubble([ser('bubble', 0, { xs, vals, sizes: [4, 4, 4, 4, 4], color: BLUE })], [1, 2])
    + axis('valAx', 1, 2, 'b', { min: 1, max: 5 }) + axis('valAx', 2, 1, 'l', range);
  const PLOTS2 = [
    ['column, labels ctr', group.bar([P('bar', 0, one, BLUE, 'ctr')], [1, 2]) + bars],
    ['column, labels inEnd', group.bar([P('bar', 0, one, BLUE, 'inEnd')], [1, 2]) + bars],
    ['column, labels inBase', group.bar([P('bar', 0, one, BLUE, 'inBase')], [1, 2]) + bars],
    ['horizontal bar, labels outEnd', group.bar([P('bar', 0, one, BLUE)], [1, 2], { dir: 'bar' }) + axis('catAx', 1, 2, 'l') + axis('valAx', 2, 1, 'b', range)],
    ['stack 60+25, 70+40, 75+30, 79+60, 85+20; ctr', stack(over, more) + bars],
    ['the same stack; inEnd', stack(over, more, 'inEnd') + bars],
    ['the same stack; inBase', stack(over, more, 'inBase') + bars],
    ['percent stack, maximum 0.5; ctr', stack(low, high, null, { grouping: 'percentStacked' }) + catVal({}, { min: 0, max: 0.5, code: '0%' })],
    ['area', group.area([P('area', 0, one, GREEN)], [1, 2]) + bars],
    ['stacked areas', group.area([P('area', 0, over, BLUE), P('area', 1, more, GREEN)], [1, 2], stacked) + bars],
    ['line, labels b', group.line([P('line', 0, [40, 82, 50, 95, 60], ORANGE, 'b')], [1, 2]) + bars],
    ['column, axis -80 to -20, values -90 to -5', group.bar([P('bar', 0, [-40, -5, -50, -90, -60], BLUE)], [1, 2]) + catVal({}, { min: -80, max: -20 })],
    ['bubbles at 85, 78, 2, -5 of 0 to 80', bubble([2, 3, 4, 2.5, 3.5], [85, 78, 2, -5, 40])],
    ['bubbles at x 0.8, 1, 5, 5.2 of 1 to 5', bubble([0.8, 1, 5, 5.2, 3], [40, 60, 20, 50, 40])],
  ];
  const name = 'overmax2', file = `chart-2332-${name}.pptx`;
  const list = PLOTS2.map(([label, plot], i) => ({
    id: `${name}-${String(i + 1).padStart(2, '0')}`, row: Math.floor(i / 4), col: i % 4, label,
    xml: chart(plot).replace('<c:dispBlanksAs val="gap"/>', `$&${hide}`),
  }));
  write(file, deck('Labels above the axis maximum, showDLblsOverMax 0', list));
  for (const { id, label, row, col } of list) index.push({ id, file, slide: Math.floor(row / 3) + 1, row: row % 3 + 1, column: col * 3 + 1, parameter: label, question: i(label) });
}
{
  const name = 'overmax-xlsx', file = `chart-2332-${name}.xlsx`, list = cases(name);
  const s = sheet({ id: name, title: 'Labels above the axis maximum', verify: question, cols: [['A', XLSX.MARGIN_COL], ...'BCDEFGHIJKLM'.split('').map((c) => [c, XLSX.MODULE])] });
  const parts = {}, overrides = {}, rels = [], anchors = [];
  list.forEach(({ id, label, xml, row, col }, i) => {
    const n = i + 1, top = 5 + row * 13, left = 1 + col * 4;
    s.set(`${'BFJ'[col]}${top + 1}`, `${id} ${label}`, { font: 'caption' });
    const mark = (tag, c, r) => `<xdr:${tag}><xdr:col>${c}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
    anchors.push(`<xdr:twoCellAnchor>${mark('from', left, top + 1)}${mark('to', left + 4, top + 12)}<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${n + 1}" name="${id}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>`
      + '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">'
      + `<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ${R} r:id="rId${n}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`);
    parts[`xl/charts/chart${n}.xml`] = xml;
    overrides[`xl/charts/chart${n}.xml`] = CHART_CT;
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
writeFileSync(new URL('cases-overmax.json', import.meta.url), `${JSON.stringify(index, null, 1)}\n`);
console.log(`${index.length} charts`);
