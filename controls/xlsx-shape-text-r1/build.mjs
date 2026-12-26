// Self-made controls for shape text in Excel. Run: node controls/xlsx-shape-text-r1/build.mjs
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
const lines = (n, from = 1) => Array.from({ length: n }, (_, i) => p(run(`Line ${from + i}`))).join('');
const INS = 'lIns="91440" tIns="45720" rIns="91440" bIns="45720"';
const X = (c, step = 125) => 20 + c * step;

// 1. Five 11 pt lines (about 63 pt) in boxes of 40 pt.
{
  let out = '';
  [['', 'none stated'], ['vertOverflow="overflow"', 'overflow'], ['vertOverflow="ellipsis"', 'ellipsis'], ['vertOverflow="clip"', 'clip']].forEach(([attr, name], c) => {
    ['t', 'ctr', 'b'].forEach((anchor, r) => {
      const y = 115 + r * 115;
      out += cap(X(c, 180), y - 18, `vert ${name}, anchor ${anchor}`) + box(X(c, 180), y, 100, 40, `wrap="square" ${INS} ${attr} anchor="${anchor}"`, lines(5));
    });
  });
  write('c1-vert-overflow', 'Which lines show, whole or cut, and where each baseline stands. Boxes are 40 pt high.', out);
}
// 2. The height at which the third line appears with clip.
{
  let out = '';
  for (let i = 0; i < 12; i++) {
    const h = 30 + 2 * i;
    const [c, r] = [i % 6, Math.floor(i / 6)];
    out += cap(X(c), 110 + r * 85, `clip, height ${h} pt`) + box(X(c), 110 + r * 85, 90, h, `wrap="square" ${INS} vertOverflow="clip" horzOverflow="clip"`, lines(5));
  }
  // The same with a 20 pt bottom inset: does the inset or the box edge decide?
  for (let i = 0; i < 6; i++) {
    const h = 46 + 4 * i;
    out += cap(X(i), 280, `clip, bIns 20, height ${h} pt`) + box(X(i), 280, 90, h, 'wrap="square" lIns="91440" tIns="45720" rIns="91440" bIns="254000" vertOverflow="clip" horzOverflow="clip"', lines(5));
  }
  // Other shapes and directions.
  out += cap(X(0), 400, 'clip, ellipse 90 x 70') + box(X(0), 400, 90, 70, `wrap="square" ${INS} vertOverflow="clip" horzOverflow="clip"`, lines(6), { prst: 'ellipse' });
  ['vert', 'vert270', 'eaVert'].forEach((vert, i) => {
    out += cap(X(i + 1), 400, `clip, ${vert} 40 x 70`) + box(X(i + 1), 400, 40, 70, `wrap="square" vert="${vert}" ${INS} vertOverflow="clip" horzOverflow="clip"`, lines(5));
  });
  out += cap(X(4), 400, 'clip, spAutoFit, height 30') + box(X(4), 400, 90, 30, `wrap="square" ${INS} vertOverflow="clip" horzOverflow="clip"`, lines(5), { auto: '<a:spAutoFit/>' });
  write('c2-clip-threshold', 'Which lines show in each box; does a line need its full height inside the insets or inside the box?', out);
}
// 3. Horizontal overflow, and insets that leave no room.
{
  let out = '';
  [['', 'none stated'], ['horzOverflow="overflow"', 'overflow'], ['horzOverflow="clip"', 'clip']].forEach(([attr, name], r) => {
    ['l', 'ctr', 'r'].forEach((algn, c) => {
      const y = 115 + r * 50;
      out += cap(X(c, 170) + 40, y, `horz ${name}, wrap none, ${algn}`) + box(X(c, 170) + 40, y, 70, 24, `wrap="none" ${INS} ${attr}`, p(run('A line wider than its box'), `<a:pPr algn="${algn}"/>`));
    });
    out += cap(X(3, 170) + 40, 115 + r * 50, `horz ${name}, wrap square`) + box(X(3, 170) + 40, 115 + r * 50, 50, 24, `wrap="square" ${INS} ${attr}`, p(run('Unbreakableword')));
  });
  const CROSSED = 'lIns="91440" tIns="152400" rIns="91440" bIns="152400"';
  ['', 'vertOverflow="ellipsis"', 'vertOverflow="clip"', 'vertOverflow="clip" horzOverflow="clip"'].forEach((attr, c) => {
    out += cap(X(c, 170) + 40, 290, `insets 12+12, height 16; ${attr.replace(/Overflow|"/g, '') || 'none stated'}`) + box(X(c, 170) + 40, 290, 100, 16, `wrap="square" ${CROSSED} ${attr}`, lines(2));
    out += cap(X(c, 170) + 40, 350, `insets l+r 24+24, width 40; ${attr.replace(/Overflow|"/g, '') || 'none stated'}`) + box(X(c, 170) + 40, 350, 40, 60, `wrap="square" lIns="304800" tIns="45720" rIns="304800" bIns="45720" ${attr}`, p(run('Two words')));
  });
  write('c3-horz-and-crossed', 'Is the text cut at the box, and at which edge? With crossed insets: where does it start, and how is it broken?', out);
}
// 4. List markers and indents.
{
  const pPr = (attrs, kids) => `<a:pPr ${attrs}>${kids}</a:pPr>`;
  const H = 'marL="228600" indent="-228600"';
  const num = (attrs, kids = '') => pPr(`${H}${attrs}`, `${kids}<a:buAutoNum type="arabicPeriod"/>`);
  const B = `wrap="square" ${INS}`;
  let out = cap(X(0, 190), 105, 'markers: plain, size 150 %, size 6 pt, colour, Wingdings, buNone');
  out += box(X(0, 190), 105, 170, 125, B, [
    p(run('follows red 14 pt text', { sz: 14, color: 'C00000', extra: ' b="1" i="1"' }), pPr(H, '<a:buChar char="•"/>')),
    p(run('150 percent'), pPr(H, '<a:buSzPct val="150000"/><a:buChar char="•"/>')),
    p(run('6 pt'), pPr(H, '<a:buSzPts val="600"/><a:buChar char="•"/>')),
    p(run('green marker'), pPr(H, '<a:buClr><a:srgbClr val="00B050"/></a:buClr><a:buChar char="–"/>')),
    p(run('Wingdings'), pPr(H, '<a:buFont typeface="Wingdings" charset="2"/><a:buChar char="§"/>')),
    p(run('no marker'), pPr(H, '<a:buNone/>')),
  ].join(''));
  out += cap(X(1, 190), 105, 'numbers across an empty, a plain, a level 2 and a bulleted paragraph');
  out += box(X(1, 190), 105, 170, 155, B, [
    p(run('first'), num('')), p('', num('')), p(run('after empty'), num('')), p(run('level 2'), num(' lvl="1"')), p(run('back to level 1'), num('')),
    p(run('plain')), p(run('after plain'), num('')), p(run('bullet'), pPr(H, '<a:buChar char="•"/>')), p(run('after bullet'), num('')), p(run('another scheme'), pPr(H, '<a:buAutoNum type="alphaLcParenR"/>')), p(run('starts at 5'), pPr(H, '<a:buAutoNum type="arabicPeriod" startAt="5"/>')),
  ].join(''));
  out += cap(X(2, 190), 105, 'marker without marL and indent; marker wider than the indent; list style level');
  out += box(X(2, 190), 105, 170, 80, B, [
    p(run('no marL, no indent'), '<a:pPr><a:buChar char="•"/></a:pPr>'),
    p(run('wide number'), pPr('marL="114300" indent="-114300"', '<a:buAutoNum type="arabicPeriod" startAt="1000"/>')),
    p(run('marker and 18 pt from the list style')), 
  ].join('').replace('sz="1100"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:latin typeface="Arial"/><a:cs typeface="Arial"/></a:rPr><a:t>marker', '><a:latin typeface="Arial"/></a:rPr><a:t>marker'),
  { lst: '<a:lstStyle><a:lvl1pPr marL="457200" indent="-228600"><a:buChar char="■"/><a:defRPr sz="1800"/></a:lvl1pPr></a:lstStyle>' });
  out += cap(X(3, 190), 105, 'hanging indent, tab to marL, positive indent; no markers');
  out += box(X(3, 190), 105, 170, 110, B, [
    p(run('Hanging indent without a marker, long enough to wrap'), pPr('marL="457200" indent="-457200"', '')),
    p(run('T:\ttab stops at the left margin and the text wraps there'), pPr('marL="457200" indent="-457200"', '')),
    p(run('Indent beyond the margin, text wraps here'), pPr('marL="0" indent="228600"', '')),
  ].join(''));
  const he = (t) => run(t);
  out += cap(X(0, 190), 300, 'rtl: algn none, l, r, ctr; rtl marker; rtl number');
  out += box(X(0, 190), 300, 170, 125, B, [
    p(he('שלום עולם 12 abc'), '<a:pPr rtl="1"/>'), p(he('שלום עולם 12 abc'), '<a:pPr algn="l" rtl="1"/>'), p(he('שלום עולם 12 abc'), '<a:pPr algn="r" rtl="1"/>'), p(he('שלום עולם 12 abc'), '<a:pPr algn="ctr" rtl="1"/>'),
    p(he('שלום עולם'), pPr(`${H.replace('marL', 'marR="0" marL')} algn="r" rtl="1"`, '<a:buChar char="•"/>')), p(he('שלום עולם שלום עולם שלום עולם שלום'), num(' algn="r" rtl="1"')),
  ].join(''));
  const T = 'Justified words fill the line up to the margin, but not the last line';
  out += cap(X(1, 190), 300, 'just; just with a break; dist');
  out += box(X(1, 190), 300, 170, 150, B, [
    p(run(T), '<a:pPr algn="just"/>'), p(`${run('Justified words then a break in the middle of a')}<a:br><a:rPr sz="1100"/></a:br>${run('paragraph')}`, '<a:pPr algn="just"/>'), p(run('Distributed last line'), '<a:pPr algn="dist"/>'), p(run('均等割り付け', { face: 'MS Gothic' }), '<a:pPr algn="dist"/>'),
  ].join(''));
  const br = (sz) => `<a:br><a:rPr lang="en-US"${sz ? ` sz="${sz * 100}"` : ''}/></a:br>`;
  out += cap(X(2, 190), 300, 'break sizes: none, 30 (after text), 30 (empty line), 6 (empty line); field; empty paragraph 24');
  out += box(X(2, 190), 300, 170, 200, B, [
    p(`${run('a')}${br()}${run('b')}${br(30)}${run('c')}${br()}${br(30)}${run('d')}${br()}${br(6)}${run('e')}`),
    p('<a:fld id="{00000000-0000-0000-0000-000000000001}" type="TxLink"><a:rPr lang="en-US" sz="1100"><a:solidFill><a:srgbClr val="C00000"/></a:solidFill><a:latin typeface="Arial"/></a:rPr><a:pPr/><a:t>field text</a:t></a:fld>'),
    '<a:p><a:endParaRPr lang="en-US" sz="2400"/></a:p>', p(run('after the empty paragraph')),
  ].join(''));
  write('c4-paragraphs', 'Marker position, size, face, weight and colour; numbers; which edge each line keeps; line heights.', out);
}
