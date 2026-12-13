import { DOCX } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { p, r } from '../lib/wml.mjs';

// Header rows (w:tblHeader, ECMA-376 §17.4.49) at two nesting levels: a table
// whose header row repeats, and in its second row a nested table that has a
// header row of its own and continues over three pages. The specification
// does not except nested tables; Word does not repeat their header rows.
// Expected in Word, from controls on a smaller page (not yet verified for
// this file; its Office reference PDFs are pending): the outer header row is
// at the top of pages 2, 3 and 4; the nested header row is on page 2 only,
// above nested rows 1-58; pages 3 and 4 continue with nested rows 59-117 and
// 118-130 directly below the outer header row.
const { LINES, LIVE_W } = DOCX;
const NESTED_ROWS = 2 * LINES + 10;

const tbl = (rows) => `<w:tbl><w:tblPr><w:tblW w:w="${LIVE_W}" w:type="dxa"/><w:tblLayout w:type="fixed"/>`
  + '<w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>'
  + `<w:tblGrid><w:gridCol w:w="${LIVE_W}"/></w:tblGrid>${rows}</w:tbl>`;
const tr = (trPr, content) => `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}`
  + `<w:tc><w:tcPr><w:tcW w:w="${LIVE_W}" w:type="dxa"/></w:tcPr>${content}</w:tc></w:tr>`;
const NESTED = tbl(
  tr('<w:tblHeader/>', p('', r('Nested header row')))
  + Array.from({ length: NESTED_ROWS }, (_, i) => tr('', p('', r(`Nested row ${i + 1} of ${NESTED_ROWS}`)))).join(''),
);
const TABLE = tbl(
  tr('<w:tblHeader/>', p('', r('Outer header row')))
  + tr('', NESTED + p('', r('End of the cell')))
  + tr('', p('', r('Outer row 2'))),
);

export default {
  id: 'docx-113',
  slug: 'nested-table-header-rows',
  format: 'docx',
  title: 'Header rows of a nested table',
  covers: [
    'word/document.xml|w:trPr>w:tblHeader',
    'word/document.xml|w:tc>w:tbl',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-113',
      title: 'Header rows of a nested table',
      verify: [
        'Verify: the outer header row is at the top of',
        'pages 2, 3 and 4. The nested header row is on page 2',
        'only: on pages 3 and 4 the nested rows follow the',
        `outer header row directly, up to row ${NESTED_ROWS}.`,
      ],
    }),
    { kind: 'section', type: 'nextPage' },
    { kind: 'raw', xml: TABLE },
    { kind: 'p', lines: ['This sentence follows the table.'] },
  ]),
};
