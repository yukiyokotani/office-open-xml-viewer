// Self-made controls for the list markers of shape text in Excel. Run: node controls/xlsx-shape-markers/build.mjs
import { writeFileSync } from 'node:fs';
import { sheet } from '../../tests/corpus/lib/xlsx.mjs';
import { XML_DECL, esc } from '../../tests/corpus/lib/xml.mjs';
import { zipStored } from '../../tests/corpus/lib/zip.mjs';

const PT = 12700;
const DIR = new URL('.', import.meta.url);
let id = 1;
const run = (text, { sz = 11, face = 'Arial', color = '000000', extra = '' } = {}) => `<a:r><a:rPr lang="en-US" sz="${sz * 100}"${extra}><a:solidFill><a:srgbClr val="${color}"/></a:solidFill><a:latin typeface="${face}"/><a:cs typeface="${face}"/></a:rPr><a:t>${esc(text)}</a:t></a:r>`;
const p = (content, pPr = '') => `<a:p>${pPr}${content}</a:p>`;
/** A box at x, y with size w, h (all pt). */
const box = (x, y, w, h, bodyPr, paras, { prst = 'rect', lst = '<a:lstStyle/>', auto = '' } = {}) => {
  id += 1;
  return `<xdr:absoluteAnchor><xdr:pos x="${x * PT}" y="${y * PT}"/><xdr:ext cx="${w * PT}" cy="${h * PT}"/>`
    + `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${id}" name="Box ${id}"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr>`
    + `<xdr:spPr><a:xfrm><a:off x="${x * PT}" y="${y * PT}"/><a:ext cx="${w * PT}" cy="${h * PT}"/></a:xfrm><a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom><a:noFill/><a:ln w="3175"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></xdr:spPr>`
    + `<xdr:txBody><a:bodyPr ${bodyPr}>${auto}</a:bodyPr>${lst}${paras}</xdr:txBody></xdr:sp><xdr:clientData/></xdr:absoluteAnchor>`;
};
/** Blue caption without insets above a box. */
const cap = (x, y, text, w = 150) => box(x, y - 11, w, 10, 'wrap="none" lIns="0" tIns="0" rIns="0" bIns="0"', p(run(text, { sz: 7, color: '0000FF' }))).replace('<a:ln w="3175"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>', '<a:ln><a:noFill/></a:ln>');
const write = (name, verify, shapes) => {
  const s = sheet({ id: name, title: '', verify, cols: [['A', 2], ['B', 12]] });
  s.after('<pageMargins left="0.3" right="0.3" top="0.3" bottom="0.3" header="0" footer="0"/><pageSetup paperSize="9" orientation="landscape"/><drawing r:id="rId1"/>');
  s.attach({
    parts: { 'xl/drawings/drawing1.xml': `${XML_DECL}<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${shapes}</xdr:wsDr>` },
    sheetRels: [['rId1', 'drawing', '../drawings/drawing1.xml']],
    overrides: { 'xl/drawings/drawing1.xml': 'application/vnd.openxmlformats-officedocument.drawing+xml' },
  });

  writeFileSync(new URL(`${name}.xlsx`, DIR), zipStored(s.build()));
};
const INS = 'lIns="91440" tIns="45720" rIns="91440" bIns="45720"';

const pPr = (attrs, kids = '') => `<a:pPr ${attrs}>${kids}</a:pPr>`;
const H = 'marL="228600" indent="-228600"';
const B = `wrap="square" ${INS}`;
const num = (type = 'arabicPeriod', start) => `<a:buAutoNum type="${type}"${start ? ` startAt="${start}"` : ''}/>`;
const DOT = '<a:buChar char="•"/>';
const item = (text, bu, attrs = H, opts) => p(run(text, opts), pPr(attrs, bu));
const grid = (c, r) => [20 + c * 190, 110 + r * 150];
const put = (c, r, title, paras, opts = {}, body = B, w = 170, h = 125) => cap(...grid(c, r), title) + box(...grid(c, r), w, h, body, paras, opts);

// 1. Look, default margins, levels.
{
  let out = '';
  out += put(0, 0, 'number: bold red; bold italic; first run plain, second bold; underlined', [
    item('bold red', num(), H, { color: 'C00000', extra: ' b="1"' }), item('bold italic', num(), H, { extra: ' b="1" i="1"' }),
    p(run('plain ') + run('bold', { sz: 18, color: 'C00000', extra: ' b="1"' }), pPr(H, num())), item('underlined', num(), H, { extra: ' u="sng"' }),
    item('300 percent', '<a:buSzPct val="300000"/>' + DOT), item('the line after it', DOT),
  ].join(''));
  out += put(1, 0, 'no list style: no margins; marL 36 only; indent -18 only; level 2 without margins', [
    item('no margins', DOT, ''), item('marL only', DOT, 'marL="457200"'), item('indent only', DOT, 'indent="-228600"'), item('level 2', DOT, 'lvl="1"'), item('number, no margins', num(), ''),
    p(run('level 2 without a marker'), pPr('lvl="1"')),
  ].join(''));
  const L = (n) => `lvl="${n}" marL="${228600 * (n + 1)}" indent="-228600"`;
  out += put(2, 0, 'levels: 1 1 2 2 1 2(second visit) 3 2 1; bullet on level 2; number on level 1', [
    item('level 1', num(), L(0)), item('level 1', num(), L(0)), item('level 2', num(), L(1)), item('level 2', num(), L(1)), item('level 1', num(), L(0)), item('level 2, second visit', num(), L(1)),
    item('level 3', num(), L(2)), item('level 2', num(), L(1)), item('level 1', num(), L(0)), item('bullet, level 2', DOT, L(1)), item('level 1', num(), L(0)),
  ].join(''), {}, B, 170, 145);
  out += put(3, 0, 'levels: plain level 2 text between; empty plain between; startAt 5 twice; level 2 first', [
    item('one', num()), p(run('plain, level 2'), pPr(L(1))), item('next', num()), p(''), item('after an empty plain one', num()),
    item('startAt 5', num('arabicPeriod', 5)), item('startAt 5', num('arabicPeriod', 5)), item('no startAt', num()), item('level 2 first', num('alphaLcPeriod'), L(1)), item('level 1', num()),
  ].join(''), {}, B, 170, 145);
  out += put(0, 1, 'schemes: romanLcPeriod, alphaUcPeriod 27, circleNumDbPlain, ea1JpnChsDbPeriod, arabicDbPlain, thaiNumPeriod', [
    ['romanLcPeriod', 4], ['alphaUcPeriod', 27], ['circleNumDbPlain', 3], ['ea1JpnChsDbPeriod', 12], ['arabicDbPlain', 3], ['thaiNumPeriod', 3], ['hebrew2Minus', 3],
  ].map(([type, start]) => item(type, num(type, start))).join(''));
  out += put(1, 1, 'aligned: ctr, r, just (two lines each), hanging', [
    item('centred text of two lines, centred', DOT, `${H} algn="ctr"`), item('right text of two lines, at the right', num(), `${H} algn="r"`), item('justified text of more than one line in the box', DOT, `${H} algn="just"`),
  ].join(''));
  out += put(2, 1, 'indent 0 and +18 with a marker; a tab first; a break first; Wingdings then buFontTx; Symbol', [
    item('indent 0', DOT, 'marL="228600" indent="0"'), item('indent +18, long enough to wrap here', DOT, 'marL="228600" indent="228600"'), item('\ttab first', DOT),
    p(`<a:br><a:rPr lang="en-US" sz="1100"/></a:br>${run('after a break')}`, pPr(H, DOT)), item('buFontTx', '<a:buFontTx/><a:buChar char="§"/>'), item('Symbol', '<a:buFont typeface="Symbol" charset="2"/><a:buChar char="·"/>'),
  ].join(''));
  out += put(3, 1, 'list style: level 1 bold green 14 with square, level 2 number; own buNone; own marL', [
    p(`<a:r><a:rPr lang="en-US"/><a:t>level 1</a:t></a:r>`), p(`<a:r><a:rPr lang="en-US"/><a:t>level 2</a:t></a:r>`, pPr('lvl="1"')), p(`<a:r><a:rPr lang="en-US" sz="1000" b="0"/><a:t>own 10 pt, not bold</a:t></a:r>`),
    p(`<a:r><a:rPr lang="en-US"/><a:t>own buNone</a:t></a:r>`, pPr('', '<a:buNone/>')), p(`<a:r><a:rPr lang="en-US"/><a:t>own marL 54</a:t></a:r>`, pPr('marL="685800"')),
  ].join(''), { lst: '<a:lstStyle><a:defPPr algn="r"/><a:lvl1pPr marL="228600" indent="-228600"><a:spcBef><a:spcPts val="600"/></a:spcBef><a:buChar char="■"/><a:defRPr sz="1400" b="1"><a:solidFill><a:srgbClr val="00B050"/></a:solidFill><a:latin typeface="Arial"/></a:defRPr></a:lvl1pPr><a:lvl2pPr marL="457200" indent="-228600"><a:buFont typeface="+mj-lt"/><a:buAutoNum type="arabicPeriod"/><a:defRPr sz="1100"><a:latin typeface="Arial"/></a:defRPr></a:lvl2pPr></a:lstStyle>' });
  ['vert', 'vert270', 'eaVert', 'wordArtVert'].forEach((vert, c) => {
    out += put(c, 2, `${vert}: a bullet, two numbers`, [item('bullet', DOT), item('one', num()), item('two', num())].join(''), {}, `wrap="square" vert="${vert}" ${INS}`, 90, 110);
  });
  write('m1-markers', 'Marker look and place, default margins, numbers across levels, list style, vertical text.', out);
}
// 2. The order of numbers and Latin text in right-to-left paragraphs.
{
  let out = '';
  const HE = 'שלום';
  const rows = [
    `${HE} 12 abc`, `${HE} abc 12`, `${HE} 12 ${HE}`, `${HE} 12 ${HE} abc`, `${HE}12 abc`, `12 abc ${HE}`, `12 ${HE} abc`,
    `${HE} 12, abc`, `${HE} 12-13 abc`, `${HE} 12 / 13 abc`, `${HE} 1.5 kg ${HE}`, `${HE} 12. abc`, `${HE} (12) abc`, `${HE} 12% abc`, `${HE} abc 12 / 13`, `${HE} 12!`, `12 abc`, `abc 12!`,
  ];
  const rtl = (texts) => texts.map((t) => p(run(t), '<a:pPr rtl="1"/>')).join('');
  out += put(0, 0, 'one run each, rtl', rtl(rows.slice(0, 9)), {}, B, 170, 130) + put(1, 0, 'one run each, rtl', rtl(rows.slice(9)), {}, B, 170, 130);
  out += put(2, 0, 'the same in a left-to-right paragraph', rows.slice(0, 9).map((t) => p(run(t))).join(''), {}, B, 170, 130);
  out += put(3, 0, 'two runs: number bold, then abc; a tab between; wrapped between', [
    p(run(`${HE} `) + run('12', { extra: ' b="1"' }) + run(' abc'), '<a:pPr rtl="1"/>'), p(run(`${HE} 12\tabc`), '<a:pPr rtl="1"/>'),
    p(run(`${HE} ${HE} ${HE} ${HE} ${HE} 12 abcdefgh`), '<a:pPr rtl="1"/>'),
  ].join(''), {}, B, 170, 130);
  write('m2-rtl-numbers', 'The visual order of every line. The file states the text in reading order.', out);
}
