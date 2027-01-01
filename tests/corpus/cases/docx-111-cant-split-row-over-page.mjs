import { DOCX } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { p, r } from '../lib/wml.mjs';

// A table row marked w:cantSplit (ECMA-376 §17.4.6) that is taller than a
// page: 70 lines on a page of 60. The row cannot be kept on one page. The
// document is in compatibility mode 15.
// Expected in Word, from controls on a smaller page and not yet verified for
// this file (its Office reference PDFs are pending): in mode 15 the row is
// continued like a row without w:cantSplit, so lines 1-60 fill page 2 and
// lines 61-70 follow on page 3 with the next row below them. A consumer that
// cuts the row off at the page end never shows lines 61-70.
const { LINES, LIVE_W } = DOCX;
const ROW_LINES = LINES + 10;

const tr = (trPr, content) => `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}`
  + `<w:tc><w:tcPr><w:tcW w:w="${LIVE_W}" w:type="dxa"/></w:tcPr>${content}</w:tc></w:tr>`;
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="${LIVE_W}" w:type="dxa"/><w:tblLayout w:type="fixed"/>`
  + '<w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>'
  + `<w:tblGrid><w:gridCol w:w="${LIVE_W}"/></w:tblGrid>`
  + tr('<w:cantSplit/>', Array.from({ length: ROW_LINES }, (_, i) => p('', r(`Row 1, line ${i + 1} of ${ROW_LINES}`))).join(''))
  + tr('', p('', r('Row 2')))
  + '</w:tbl>';

export default {
  id: 'docx-111',
  slug: 'cant-split-row-over-page',
  format: 'docx',
  title: 'cantSplit row taller than a page',
  covers: [
    'word/document.xml|w:trPr>w:cantSplit',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-111',
      title: 'Over-page cantSplit row',
      verify: [
        `Verify: every line of row 1 is shown, 1 to ${ROW_LINES}.`,
        `Lines 1-${LINES} fill page 2; lines ${LINES + 1}-${ROW_LINES}, row 2`,
        'and the last sentence are on page 3.',
      ],
    }),
    { kind: 'section', type: 'nextPage' },
    { kind: 'raw', xml: TABLE },
    { kind: 'p', lines: ['This sentence follows the table.'] },
  ]),
};
