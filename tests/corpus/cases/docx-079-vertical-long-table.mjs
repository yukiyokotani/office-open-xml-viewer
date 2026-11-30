import { DOCX } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { p, r } from '../lib/wml.mjs';
import { esc } from '../lib/xml.mjs';

// A block table longer than one page band of a vertical (tbRl) section
// (issue #2423). In tbRl the lines run down the page and stack from right
// to left; a page band holds 38 lines of 12 pt across the 165 mm live width.
//   A. One column: a table of a repeated header row (w:tblHeader) and 16
//      body rows of 2 or 3 lines (40 lines of rows), so it continues on the
//      next page with the header row repeated. Row 6 opens with a paragraph
//      that has w:framePr (anchored to the text).
//   B. One column: 37 lines of text leave less than one 3-line row of the
//      band; the next table's rows cannot split (w:cantSplit), so the table
//      starts the next page.
//   C. Control: the table of A in a two-column tbRl section, narrowed to
//      80 mm so it fits the 124.5 mm column extent; it runs from column 1
//      to column 2 and on to the next page, repeating its header row.
// Word decides the table placement in vertical sections: compare the
// Office PDF.
const { span, GUTTER } = DOCX;
const BORDER = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
  .map((n) => `<w:${n} w:val="single" w:sz="4" w:space="0" w:color="000000"/>`).join('');
const FRAME = `<w:framePr w:w="${span(1, 1)}" w:wrap="around" w:vAnchor="text" w:hAnchor="text"/>`;
const lines = (texts) => `<w:r>${texts.map((x, i) => `${i ? '<w:br/>' : ''}<w:t>${esc(x)}</w:t>`).join('')}</w:r>`;

const cell = (w, content) => `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/></w:tcPr>${content}</w:tc>`;
const table = (grid, rows, trPr = () => '') => '<w:tbl><w:tblPr>'
  + `<w:tblW w:w="${grid[0] + grid[1]}" w:type="dxa"/><w:tblBorders>${BORDER}</w:tblBorders>`
  + '<w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>'
  + `<w:tblGrid>${grid.map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>`
  + rows.map((row, i) => `<w:tr>${trPr(i) ? `<w:trPr>${trPr(i)}</w:trPr>` : ''}${row.map((c, k) => cell(grid[k], c)).join('')}</w:tr>`).join('')
  + '</w:tbl>';

/** Header row and 16 body rows of 2 or 3 lines; row 6 opens with a frame. */
const longRows = () => [
  [p('', r('見出し行、列 1。')), p('', r('見出し行、列 2。各ページで繰り返す。'))],
  ...Array.from({ length: 16 }, (_, k) => {
    const n = k + 1;
    const body = n % 2 ? [`行 ${n}、列 1、一行目。`, '二行目。', '三行目。'] : [`行 ${n}、列 1、一行目。`, '二行目。'];
    const first = n === 6 ? p(FRAME, r('行 6 の枠の段落（framePr、文字基準）。')) : '';
    return [first + p('', lines(body)), p('', r(`行 ${n}、列 2。`))];
  }),
];
const LONG = longRows();
const raw = (xml) => ({ kind: 'raw', height: NaN, xml });
const jp = (text, extra = {}) => ({ kind: 'p', runs: [r(text)], ...extra });
const capJ = (text) => ({ kind: 'p', style: 'caption', runs: [r(text, '<w:b/>')] });
const filler = (from, to) => ({ kind: 'p', runs: [lines(Array.from({ length: to - from + 1 }, (_, k) => `第 ${from + k} 行。表の前の本文。`))] });

export default {
  id: 'docx-079',
  slug: 'vertical-long-table',
  format: 'docx',
  title: 'Long table, vertical',
  // Vertical sections do not sit on the 60-line grid.
  offGrid: true,
  covers: [
    'word/document.xml|w:textDirection@w:val=tbRl',
    'word/document.xml|w:trPr>w:tblHeader',
    'word/document.xml|w:trPr>w:cantSplit',
    'word/document.xml|w:framePr@w:vAnchor=text',
    'word/document.xml|w:framePr@w:hAnchor=text',
    'word/document.xml|w:sectPr>w:cols',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-079',
      title: 'Long table, vertical',
      verify: [
        'Verify: A runs over pages 2-3, its header row repeated;',
        'B starts on page 5, after 37 lines on page 4; C runs',
        'from column 1 to column 2, header row repeated.',
      ],
    }),
    { kind: 'p', style: 'caption', lines: ['From page 2: A long table, B table after 37 lines, C two columns.'], at: DOCX.rowLine(2) },
    { kind: 'section', type: 'nextPage', textDirection: 'tbRl' },
    capJ('A. 一段、縦書き。見出し行つきの長い表。'),
    raw(table([span(1, 2), span(3, 4)], LONG, (i) => (i === 0 ? '<w:tblHeader/>' : ''))),
    jp('表の後の段落。'),
    { kind: 'section', type: 'nextPage', textDirection: 'tbRl' },
    capJ('B. 第 1 行。この見出しから 37 行の後、分割できない行の表は次のページから始まる。'),
    filler(2, 37),
    raw(table([span(1, 2), span(3, 4)], [1, 2, 3].map((n) => [p('', lines([`行 ${n}、一行目。`, '二行目。', '三行目。'])), p('', r(`行 ${n}、列 2。`))]), () => '<w:cantSplit/>')),
    jp('表の後の段落。'),
    { kind: 'section', type: 'nextPage', textDirection: 'tbRl', cols: { num: 2, space: GUTTER } },
    capJ('C. 二段、縦書き（対照）。同じ表を 80 mm に狭めた。'),
    raw(table([span(1, 1), span(2, 2)], LONG, (i) => (i === 0 ? '<w:tblHeader/>' : ''))),
    jp('表の後の段落。'),
  ]),
};
