import { DOCX } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { p, r } from '../lib/wml.mjs';

// A repeated header row (w:tblHeader, ECMA-376 §17.4.49) above a w:cantSplit
// row (§17.4.6) taller than two pages: 130 lines on pages of 60. The
// specification does not say whether the header row is repeated on a page
// where it leaves the row below it short. The document is in compatibility
// mode 15.
// Expected in Word, from controls on a smaller page and not yet verified for
// this file (its Office reference PDFs are pending): the header row stands
// alone on page 2, pages 3 and 4 hold 60 lines of the row each without the
// header row, and page 5 repeats the header row above the last 10 lines,
// because only there does the rest of the row fit below it.
const { LINES, LIVE_W } = DOCX;
const ROW_LINES = 2 * LINES + 10;

const tr = (trPr, content) => `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}`
  + `<w:tc><w:tcPr><w:tcW w:w="${LIVE_W}" w:type="dxa"/></w:tcPr>${content}</w:tc></w:tr>`;
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="${LIVE_W}" w:type="dxa"/><w:tblLayout w:type="fixed"/>`
  + '<w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>'
  + `<w:tblGrid><w:gridCol w:w="${LIVE_W}"/></w:tblGrid>`
  + tr('<w:tblHeader/>', p('', r('Header row, line 1 of 2')) + p('', r('Header row, line 2 of 2')))
  + tr('<w:cantSplit/>', Array.from({ length: ROW_LINES }, (_, i) => p('', r(`Row 1, line ${i + 1} of ${ROW_LINES}`))).join(''))
  + tr('', p('', r('Row 2')))
  + '</w:tbl>';

export default {
  id: 'docx-112',
  slug: 'repeated-header-above-over-page-row',
  format: 'docx',
  title: 'Repeated header row above a row taller than a page',
  covers: [
    'word/document.xml|w:trPr>w:tblHeader',
    'word/document.xml|w:trPr>w:cantSplit',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-112',
      title: 'Header row above an over-page row',
      verify: [
        `Verify: every line of row 1 is shown, 1 to ${ROW_LINES}.`,
        'The header row is alone on page 2, absent from pages 3 and 4,',
        `and repeated on page 5 above lines ${2 * LINES + 1}-${ROW_LINES} and row 2.`,
      ],
    }),
    { kind: 'section', type: 'nextPage' },
    { kind: 'raw', xml: TABLE },
    { kind: 'p', lines: ['This sentence follows the table.'] },
  ]),
};
