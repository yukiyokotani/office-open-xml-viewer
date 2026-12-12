import { DOCX } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { p, r } from '../lib/wml.mjs';

// A table cell whose top margin (w:tcMar, ECMA-376 §17.4.68) is one line
// taller than the page's body area, with a table nested in the cell
// (§17.4.38). No page can hold the margin, so the cell's content never has
// room on any page. A consumer that asks for a page with more room for the
// row never finds one: it must place the row where it is and go on.
// Expected in Word, from controls on a smaller page and not yet verified for
// this file (its Office reference PDFs are pending): the margin is kept, the
// nested row is placed after it, past the end of the body area, and the row
// continues on the next page.
const { LINE, LINES, LIVE_W } = DOCX;

const RULES = '<w:tblBorders>' + ['top', 'left', 'bottom', 'right']
  .map((n) => `<w:${n} w:val="single" w:sz="4" w:space="0" w:color="000000"/>`).join('') + '</w:tblBorders>';
const NO_MARGINS = '<w:tblCellMar>' + ['top', 'left', 'bottom', 'right']
  .map((n) => `<w:${n} w:w="0" w:type="dxa"/>`).join('') + '</w:tblCellMar>';
const tbl = (rules, cellPr, content) => `<w:tbl><w:tblPr><w:tblW w:w="${LIVE_W}" w:type="dxa"/>${rules}`
  + `<w:tblLayout w:type="fixed"/>${NO_MARGINS}</w:tblPr><w:tblGrid><w:gridCol w:w="${LIVE_W}"/></w:tblGrid>`
  + `<w:tr><w:tc><w:tcPr><w:tcW w:w="${LIVE_W}" w:type="dxa"/>${cellPr}</w:tcPr>${content}</w:tc></w:tr></w:tbl>`;

const NESTED = tbl('', '', p('', r('Nested row')));
const OUTER = tbl(RULES, `<w:tcMar><w:top w:w="${(LINES + 1) * LINE}" w:type="dxa"/></w:tcMar>`, NESTED + p(''));

export default {
  id: 'docx-109',
  slug: 'nested-table-over-page-cell-margin',
  format: 'docx',
  title: 'Nested table under an over-page cell margin',
  covers: [
    'word/document.xml|w:tcMar>w:top',
    'word/document.xml|w:tc>w:tbl',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-109',
      title: 'Over-page cell margin',
      verify: [
        'Verify: the document opens. From page 2 a',
        `table cell has a top margin of ${LINES + 1} lines, one`,
        'more than a page holds. The last sentence',
        'follows the table on a later page.',
      ],
    }),
    { kind: 'section', type: 'nextPage' },
    { kind: 'raw', xml: OUTER },
    { kind: 'p', lines: ['This sentence follows the table.'] },
  ]),
};
