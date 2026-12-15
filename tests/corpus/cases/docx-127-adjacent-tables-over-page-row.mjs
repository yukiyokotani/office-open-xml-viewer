import { DOCX } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { p, r } from '../lib/wml.mjs';

// A row with a minimum height (w:trHeight w:hRule="atLeast", ECMA-376
// §17.4.80) of 70 lines on pages of 60, without w:cantSplit, whose one line
// is bottom-aligned in its cell (w:vAlign, §17.4.83), between two one-line
// rows.
//   A. The three rows in one table.
//   B. The same rows in two tables of one table style with nothing between
//      them: row 1 in the first, rows 2 and 3 in the second. Such tables
//      are one table (§17.4.37), so B lays out as A (#2610).
// Expected, not yet verified in Word (the Office reference PDFs are
// pending): A and B are the same. This library starts row 2 on a page of
// its own, clips it at the bottom margin and sets its line at the top of
// the row, since no page shows the bottom of the row; row 3 starts the next
// page.
const { LINE, LINES, LIVE_W } = DOCX;
const ROW_LINES = LINES + 10;
const STYLE = 'AdjacentTables';

const rule = (side) => `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="000000"/>`;
const tr = (trPr, tcPr, content) => `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}`
  + `<w:tc><w:tcPr><w:tcW w:w="${LIVE_W}" w:type="dxa"/>${tcPr}</w:tcPr>${content}</w:tc></w:tr>`;
const table = (rows) => `<w:tbl><w:tblPr><w:tblStyle w:val="${STYLE}"/><w:tblW w:w="${LIVE_W}" w:type="dxa"/>`
  + '<w:tblLayout w:type="fixed"/>'
  + `<w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH'].map(rule).join('')}</w:tblBorders>`
  + '<w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>'
  + `<w:tblGrid><w:gridCol w:w="${LIVE_W}"/></w:tblGrid>${rows}</w:tbl>`;
const rows = (name) => [
  tr('', '', p('', r(`${name} row 1`))),
  tr(`<w:trHeight w:val="${ROW_LINES * LINE}" w:hRule="atLeast"/>`, '<w:vAlign w:val="bottom"/>',
    p('', r(`${name} row 2, at least ${ROW_LINES} lines, bottom-aligned`))),
  tr('', '', p('', r(`${name} row 3`))),
];
const [A1, A2, A3] = rows('A');
const [B1, B2, B3] = rows('B');

export default {
  id: 'docx-127',
  slug: 'adjacent-tables-over-page-row',
  format: 'docx',
  title: 'Adjacent tables with a row taller than a page',
  covers: [
    'word/document.xml|w:tblPr>w:tblStyle',
    'word/document.xml|w:trHeight@w:hRule=atLeast',
    'word/document.xml|w:vAlign@w:val=bottom',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-127',
      title: 'Adjacent tables over a page',
      verify: [
        'Verify: B, two adjacent tables of one style,',
        'lays out as A, one table. Row 2 of each starts',
        'a page and is clipped at the bottom margin;',
        'row 3 starts the next page.',
      ],
    }),
    { kind: 'section', type: 'nextPage' },
    { kind: 'raw', xml: table(A1 + A2 + A3) },
    { kind: 'p', lines: ['This sentence follows table A.'] },
    { kind: 'section', type: 'nextPage' },
    { kind: 'raw', xml: table(B1) + table(B2 + B3) },
    { kind: 'p', lines: ['This sentence follows tables B.'] },
  ], {
    styles: `<w:style w:type="table" w:styleId="${STYLE}"><w:name w:val="Adjacent Tables"/></w:style>`,
  }),
};
