import { DOCX } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { p, r } from '../lib/wml.mjs';

// The least height of a row (w:trHeight hRule atLeast, ECMA-376 §17.4.80)
// and the top and bottom margins of its cells (w:tcMar, §17.4.68). Word puts
// the margins on top of the minimum. Each row has a minimum of two lines;
// column 1 has the margins, column 2 names the row, column 3 has none.
//   1  no margins: 24 pt
//   2  6 pt above and below, in all cells: 36 pt
//   3  6 pt above and below, in the first cell only: 36 pt
//   4  6 pt above in the first cell, 6 pt below in the last: compare the PDF
//   5  6 pt above and below, three lines of text: 48 pt, the text decides
//   6  as 2 without w:hRule: 36 pt
//   7  as 2 with hRule exact: compare the PDF
// B: 5 lines are left on the page. Two rows of 24 + 12 pt do not fit, so the
// second starts the next page.
const { LINE, LINES, span } = DOCX;
const W1 = span(1, 1);
const HALF = LINE / 2;
const EXACT = `<w:spacing w:before="0" w:after="0" w:line="${LINE}" w:lineRule="exact"/>`;
const line = (text) => p(EXACT, r(text));
const margins = ([top, bottom]) => top || bottom
  ? `<w:tcMar>${top ? `<w:top w:w="${top}" w:type="dxa"/>` : ''}${bottom ? `<w:bottom w:w="${bottom}" w:type="dxa"/>` : ''}</w:tcMar>` : '';
const cell = (texts, margin) => `<w:tc><w:tcPr><w:tcW w:w="${W1}" w:type="dxa"/>${margins(margin)}</w:tcPr>${texts.map(line).join('')}</w:tc>`;
const NONE = [0, 0];
const BOTH = [HALF, HALF];

const row = (name, cellMargins, { rule = ' w:hRule="atLeast"', texts = [name] } = {}) => '<w:tr><w:trPr><w:cantSplit/>'
  + `<w:trHeight w:val="${2 * LINE}"${rule}/></w:trPr>`
  + cell(texts, cellMargins[0]) + cell(['two lines at least'], cellMargins[1]) + cell(['cell 3'], cellMargins[2]) + '</w:tr>';
const table = (rows) => `<w:tbl><w:tblPr><w:tblW w:w="${3 * W1}" w:type="dxa"/><w:tblBorders>`
  + ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((side) => `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="000000"/>`).join('')
  + '</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>'
  + `<w:gridCol w:w="${W1}"/>`.repeat(3) + `</w:tblGrid>${rows.join('')}</w:tbl>`;

export default {
  id: 'docx-172',
  slug: 'row-minimum-cell-margins',
  format: 'docx',
  title: 'Least row height and cell margins',
  covers: [
    'word/document.xml|w:trPr>w:trHeight',
    'word/document.xml|w:trHeight@w:hRule=atLeast',
    'word/document.xml|w:trHeight@w:hRule=exact',
    'word/document.xml|w:tcMar>w:top',
    'word/document.xml|w:tcMar>w:bottom',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-172',
      title: 'Row minimum',
      verify: [
        'Verify: rows 2, 3 and 6 are half as high again as',
        'row 1, row 5 twice as high; row B2 is on page 3.',
        'Rows 4 and 7: compare the PDF.',
      ],
    }),
    { kind: 'raw', at: DOCX.rowLine(2), height: 23, xml: table([
      row('1. no margins', [NONE, NONE, NONE]),
      row('2. all cells', [BOTH, BOTH, BOTH]),
      row('3. first cell only', [BOTH, NONE, NONE]),
      row('4. first top, last bottom', [[HALF, 0], NONE, [0, HALF]]),
      row('5', [BOTH, BOTH, BOTH], { texts: ['5. three lines', 'line 2', 'line 3'] }),
      row('6. no rule', [BOTH, BOTH, BOTH], { rule: '' }),
      row('7. exact', [BOTH, BOTH, BOTH], { rule: ' w:hRule="exact"' }),
    ]) },
    { kind: 'p', lines: ['After table A.'] },
    { kind: 'section', type: 'nextPage' },
    { kind: 'raw', height: NaN, xml: Array.from({ length: LINES - 5 }, (_, i) => line(`filler ${i + 1}`)).join('')
      + table([row('B1', [BOTH, BOTH, BOTH]), row('B2', [BOTH, BOTH, BOTH])]) },
    { kind: 'p', lines: ['After table B.'] },
  ]),
};
