import { DOCX } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { p, r } from '../lib/wml.mjs';

// A cell merged down the rows beside it (w:vMerge, ECMA-376 §17.4.84) that
// does not fit the rest of the page. Each case starts a page, fills it down
// to a few lines, and ends with a table whose first column is one merged
// cell. The rows stay on the page as long as their own cells fit it, the
// merged cell runs on beside them, and the last row holds what it has left:
//   A. six lines left, four rows of one line: all rows stay, and the merged
//      cell goes on alone on the next page.
//   B. three lines left: row 4 starts the next page.
//   C. as A, with w:cantSplit: row 4 moves with the rest of the merged cell.
//   D. five lines left, rows of two lines: row 3 is cut between its lines.
//   E. six lines left, rows of at least two lines (w:trHeight): both stay.
//   F. as A, with a third column merged down the first two rows only.
const { LINE, LINES, span } = DOCX;
const W1 = span(1, 1);
const EXACT = `<w:spacing w:before="0" w:after="0" w:line="${LINE}" w:lineRule="exact"/>`;
const line = (text) => p(EXACT, r(text));
const lines = (name, count) => Array.from({ length: count }, (_, i) => line(`${name} ${i + 1}`)).join('');
const cell = (content, merge = '') => `<w:tc><w:tcPr><w:tcW w:w="${W1}" w:type="dxa"/>${merge}</w:tcPr>${content}</w:tc>`;
const OPEN = '<w:vMerge w:val="restart"/>';
const GO_ON = '<w:vMerge/>';

const table = ({ rows, merged, trPr = '', second, tblpPr = '' }) => {
  const columns = second ? 3 : 2;
  const body = rows.map((count, i) => `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}`
    + cell(i === 0 ? lines('merged', merged) : line(''), i === 0 ? OPEN : GO_ON)
    + cell(lines(`row ${i + 1}, line`, count))
    + (second ? i === 0 ? cell(lines('second', second.lines), OPEN)
      : i < second.rows ? cell(line(''), GO_ON) : cell(line(`beside row ${i + 1}`)) : '')
    + '</w:tr>').join('');
  return `<w:tbl><w:tblPr>${tblpPr}<w:tblW w:w="${columns * W1}" w:type="dxa"/><w:tblBorders>`
    + ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((side) => `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="000000"/>`).join('')
    + '</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>'
    + `<w:gridCol w:w="${W1}"/>`.repeat(columns) + `</w:tblGrid>${body}</w:tbl>`;
};

// The page holds `left` lines and a half below the filler. Also used by docx-183.
export const pageCase = (title, left, options) => [
  { kind: 'section', type: 'nextPage' },
  {
    kind: 'raw',
    height: NaN,
    xml: line(title)
      + Array.from({ length: LINES - left - 2 }, (_, i) => line(`filler ${i + 1}`)).join('')
      + p(`<w:spacing w:before="0" w:after="0" w:line="${LINE / 2}" w:lineRule="exact"/>`, '')
      + table(options),
  },
  { kind: 'p', lines: ['After the table.'] },
];

export default {
  id: 'docx-163',
  slug: 'merged-cell-page-cut',
  format: 'docx',
  title: 'Merged cells cut by the page end',
  covers: [
    'word/document.xml|w:tcPr>w:vMerge',
    'word/document.xml|w:vMerge@w:val=restart',
    'word/document.xml|w:trPr>w:cantSplit',
    'word/document.xml|w:trHeight@w:hRule=atLeast',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-163',
      title: 'Merged cells at the page end',
      verify: [
        'Verify: rows stay beside the merged cell while they',
        'fit the page; row 4 moves in B and C, row 3 is cut in',
        'D; the merged lines count on over the page end.',
      ],
    }),
    ...pageCase('A. Six lines left, four rows of one line', 6, { rows: [1, 1, 1, 1], merged: 12 }),
    ...pageCase('B. Three lines left, four rows of one line', 3, { rows: [1, 1, 1, 1], merged: 12 }),
    ...pageCase('C. As A, rows that are not cut', 6, { rows: [1, 1, 1, 1], merged: 12, trPr: '<w:cantSplit/>' }),
    ...pageCase('D. Five lines left, four rows of two lines', 5, { rows: [2, 2, 2, 2], merged: 12 }),
    ...pageCase('E. Six lines left, two rows of at least two lines', 6, { rows: [1, 1], merged: 10, trPr: `<w:trHeight w:val="${2 * LINE}" w:hRule="atLeast"/>` }),
    ...pageCase('F. As A, a second cell merged down two rows', 6, { rows: [1, 1, 1, 1], merged: 12, second: { rows: 2, lines: 6 } }),
  ]),
};
