import { DOCX } from '../lib/grid.mjs';
import { R_NS, docxPackage, header } from '../lib/docx.mjs';
import { NOTE_PARTS, NOTE_STYLES, footnotesXml, noteRef } from '../lib/notegrid.mjs';
import { p, r } from '../lib/wml.mjs';

// Tables in vertical sections (tbRl; tbLrV in D), wider than the 254 mm
// extent of a line: two columns of 165 mm (330 mm). Rows carry footnote
// references. One page per variant:
//   A. Page 2, tbRl, one column.
//   B. Page 3, tbRl, two columns (each 80 mm wide in the line direction).
//   C. Page 4, tbRl, one column; the table's second row holds a paragraph
//      with w:framePr positioned from the page (hAnchor and vAnchor page).
//   D. Page 5, tbLrV, one column, as A.
// Where Word puts the table and how it narrows or clips it is Word's
// decision: compare the Office PDF. Issue #2326, fix deferred (#2326).
const { span, colStart, lineTop, MARGIN } = DOCX;
const W2 = [span(1, 4), span(1, 4)];
const raw = (xml) => ({ kind: 'raw', height: NaN, xml });
const caption = (text, extra = {}) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], ...extra });
const FRAME = `<w:framePr w:w="${span(1, 1)}" w:h="${span(1, 1)}" w:hRule="exact" w:wrap="around" w:vAnchor="page" w:hAnchor="page" w:x="${MARGIN.left + colStart(2)}" w:y="${MARGIN.top + lineTop(21)}"/>`;

const cell = (w, content) => `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/></w:tcPr>${content}</w:tc>`;
const table = (rows) => '<w:tbl><w:tblPr>'
  + `<w:tblW w:w="${W2[0] + W2[1]}" w:type="dxa"/><w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((n) => `<w:${n} w:val="single" w:sz="4" w:space="0" w:color="000000"/>`).join('')}</w:tblBorders>`
  + '<w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>'
  + `<w:tblGrid>${W2.map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>`
  + rows.map((row) => `<w:tr>${row.map((c, i) => cell(W2[i], c)).join('')}</w:tr>`).join('')
  + '</w:tbl>';
const rowsOf = (frameRow, n) => [
  [p('', r('行 1、列 1。') + noteRef(n)), p('', r('行 1、列 2。'))],
  [frameRow ? p(FRAME, r('枠の段落。ページ基準。')) + p('', r('行 2、列 1。')) : p('', r('行 2、列 1。')), p('', r('行 2、列 2。') + noteRef(n + 1))],
  [p('', r('行 3、列 1。')), p('', r('行 3、列 2。'))],
];
const page = (label, n, frameRow = false) => [
  caption(label),
  raw(table(rowsOf(frameRow, n))),
  { kind: 'p', runs: [r('表の後の段落。')] },
];
const NOTES = Array.from({ length: 8 }, (_, k) => [k + 1, `脚注 ${k + 1}、表の行 ${(k % 2) + 1}。`, '二段落目。']);

export default {
  id: 'docx-074',
  slug: 'vertical-section-tables',
  format: 'docx',
  title: 'Tables in vertical sections',
  // Vertical sections, a table wider than the line extent and a footnote area
  // do not sit on the 60-line grid.
  offGrid: true,
  covers: [
    'word/document.xml|w:textDirection@w:val=tbRl',
    'word/document.xml|w:textDirection@w:val=tbLrV',
    'word/document.xml|w:tbl>w:tr',
    'word/document.xml|w:r>w:footnoteReference',
    'word/document.xml|w:framePr@w:vAnchor=page',
    'word/document.xml|w:framePr@w:hAnchor=page',
    'word/document.xml|w:sectPr>w:cols',
    'word/footnotes.xml|w:footnotes>w:footnote',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-074',
      title: 'Tables in vertical sections',
      verify: [
        'Verify: pages 2-5 hold a 330 mm wide table in a 254 mm',
        'line extent, with note references. Fix deferred (#2326):',
        'compare the Office PDF for the table and the frame.',
      ],
    }),
    caption('Pages 2-5: A tbRl, B tbRl two columns, C frame row, D tbLrV.', { at: DOCX.rowLine(2), before: 0 }),
    { kind: 'section', type: 'nextPage', textDirection: 'tbRl' },
    ...page('A. 一段、縦書き。', 1),
    { kind: 'section', type: 'nextPage', textDirection: 'tbRl', cols: { num: 2, space: DOCX.GUTTER } },
    ...page('B. 二段、縦書き。', 3),
    { kind: 'section', type: 'nextPage', textDirection: 'tbRl' },
    ...page('C. 行内の枠。', 5, true),
    { kind: 'section', type: 'nextPage', textDirection: 'tbLrV' },
    ...page('D. 一段、tbLrV。', 7),
  ], {
    ns: [R_NS],
    styles: NOTE_STYLES,
    parts: { 'word/footnotes.xml': footnotesXml(NOTES) },
    ...NOTE_PARTS,
  }),
};
