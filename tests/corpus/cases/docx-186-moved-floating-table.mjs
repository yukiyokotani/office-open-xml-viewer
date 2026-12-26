import { DOCX } from '../lib/grid.mjs';
import { docxPackage, header, run } from '../lib/docx.mjs';
import { p } from '../lib/wml.mjs';

// Floating tables (w:tblpPr, ECMA-376 §17.4.57) anchored to the paragraph after
// them, at the foot of a page. When no row fits, the table moves to the next
// page with that paragraph and stands w:tblpY below it there, as it would on
// one page. One case every two pages:
//   A. Offset three and a half lines, no line left.
//   B. Offset one and a half lines, two lines left, the first row four lines high.
//   C. Offset no line, no line left.
//   D. Offset one and a half lines, four lines left: two rows fit, so the table
//      is cut and goes on at the top of the text.
// The half lines keep the table off the line edges, where rounding decides.
const { LINE, LINES, span } = DOCX;
const CELL = span(1, 1);
const WIDTH = 2 * CELL;
const borders = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
  .map((side) => `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="000000"/>`).join('');
const table = (offset, rowLines) => '<w:tbl><w:tblPr>'
  + `<w:tblpPr w:leftFromText="${LINE}" w:rightFromText="${LINE}" w:vertAnchor="text" w:horzAnchor="margin" w:tblpX="1" w:tblpY="${Math.max(1, offset * LINE)}"/>`
  + `<w:tblW w:w="${WIDTH}" w:type="dxa"/><w:tblBorders>${borders}</w:tblBorders><w:tblLayout w:type="fixed"/>`
  + '<w:tblCellMar><w:left w:w="60" w:type="dxa"/><w:right w:w="60" w:type="dxa"/></w:tblCellMar></w:tblPr>'
  + `<w:tblGrid><w:gridCol w:w="${CELL}"/><w:gridCol w:w="${CELL}"/></w:tblGrid>${[1, 2, 3].map((row) => (
    `<w:tr><w:trPr><w:trHeight w:val="${rowLines * LINE}" w:hRule="atLeast"/></w:trPr>${[1, 2].map((cell) => (
      `<w:tc><w:tcPr><w:tcW w:w="${CELL}" w:type="dxa"/></w:tcPr>${p('', run(`Row ${row}, cell ${cell}`))}</w:tc>`)).join('')}</w:tr>`)).join('')}</w:tbl>`;
const text = (from, to) => Array.from({ length: to - from + 1 }, (_, i) => `Text line ${from + i}`);
const pageCase = (title, left, offset, rowLines = 1) => [
  { kind: 'p', style: 'caption', bold: true, pageBreakBefore: true, lines: [title] },
  { kind: 'p', lines: text(2, LINES - left) },
  { kind: 'raw', xml: table(offset, rowLines), height: NaN },
  { kind: 'p', lines: ['The anchor paragraph.'], height: NaN },
  { kind: 'p', lines: ['Text after 1', 'Text after 2', 'Text after 3', 'Text after 4', 'Text after 5'] },
];

export default {
  id: 'docx-186',
  slug: 'moved-floating-table',
  format: 'docx',
  title: 'Floating tables that move to the next page',
  covers: [
    'word/document.xml|w:tblPr>w:tblpPr',
    'word/document.xml|w:trHeight@w:hRule=atLeast',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-186',
      title: 'Floating tables that move',
      verify: [
        'Verify: in A and B the table stands below three',
        'lines and one line of text at the top of a page;',
        'in D two rows stay and the last starts the page.',
      ],
    }),
    ...pageCase('A. Below three lines of text, no line left', 0, 3.5),
    ...pageCase('B. Below one line of text, two lines left, rows of four lines', 2, 1.5, 4),
    ...pageCase('C. At the anchor, no line left', 0, 0),
    ...pageCase('D. Below one line, four lines left', 4, 1.5),
  ]),
};
